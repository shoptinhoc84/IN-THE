import io
import os
import re
import unicodedata
import zipfile
import cv2
import numpy as np
import pandas as pd
import streamlit as st
from PIL import Image
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

st.set_page_config(
    page_title="Tạo Thẻ Học Viên & Giáo Viên - Nguyễn Trình",
    page_icon="🪪",
    layout="wide"
)

MAX_IMAGE_SIDE = 1800
RANK_OPTIONS = ["B", "B1", "B2", "C", "C1", "D", "D1", "D2", "E", "FC", "FE"]

if "student_uploader_key" not in st.session_state:
    st.session_state["student_uploader_key"] = 0
if "teacher_uploader_key" not in st.session_state:
    st.session_state["teacher_uploader_key"] = 0


def reset_student_tab():
    st.session_state["student_uploader_key"] += 1
    st.session_state.pop("student_docx_bytes", None)
    st.session_state.pop("student_docx_name", None)
    st.rerun()


def reset_teacher_tab():
    st.session_state["teacher_uploader_key"] += 1
    st.session_state.pop("teacher_docx_bytes", None)
    st.session_state.pop("teacher_docx_name", None)
    st.rerun()


# ==========================================
# 1. XỬ LÝ CHUẨN HÓA TÊN & KHỚP ẢNH
# ==========================================
def normalize_name(text: str) -> str:
    if not text:
        return ""
    text = os.path.splitext(str(text))[0]
    text = re.sub(r"^[\d\s\.\-\_]+", "", text)
    text = unicodedata.normalize("NFC", text).strip().upper()
    text = re.sub(r"\s+", " ", text)
    return text


def remove_accents(text: str) -> str:
    text = text.replace("Đ", "D").replace("đ", "d")
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join([c for c in nfkd if not unicodedata.combining(c)]).upper()


def show_compact_horizontal_adjustment(names, select_key: str, slider_prefix: str):
    """Chỉ hiển thị một bộ chọn + một thanh căn ngang cho một ảnh tại một thời điểm."""
    names = list(dict.fromkeys([str(n) for n in names if str(n).strip()]))
    if not names:
        return
    st.markdown("**Căn ngang ảnh riêng lẻ (không ảnh hưởng ảnh khác)**")
    selected_name = st.selectbox(
        "Chọn học viên / giáo viên cần chỉnh",
        names,
        key=select_key,
        label_visibility="collapsed"
    )
    safe_key = re.sub(r"[^A-Z0-9]+", "_", normalize_name(selected_name))[:60]
    slider_key = f"{slider_prefix}_{safe_key}"
    st.slider(
        f"Căn ngang: {selected_name} · trái / phải (%)",
        min_value=-15, max_value=15, step=1,
        value=int(st.session_state.get(slider_key, 0)),
        key=slider_key,
        help="0 = giữ nguyên ảnh. Chỉ ảnh đang chọn được dịch; các ảnh khác không thay đổi."
    )


def clean_course_label(raw_val: str, default_val: str = "CE-16") -> str:
    s = re.sub(r"\s+", " ", str(raw_val or "")).strip()
    if not s or s.lower() == "nan":
        return default_val
    s = re.sub(r"\.20\d{2}$", "", s)
    s = s.replace(".", "-").upper()
    s = re.sub(r"\s+(T2|T3|T4|T5|T6|T7|CN).*$", "", s, flags=re.IGNORECASE).strip()
    return s


# ==========================================
# 2. TỰ ĐỘNG CẮT VIỀN SCAN & CROP CHUẨN KHUNG ẢNH THẺ
# ==========================================
def _load_haar_cascade(filename: str):
    data_obj = getattr(cv2, "data", None)
    cascade_dir = getattr(data_obj, "haarcascades", None) if data_obj is not None else None
    candidates = []
    if cascade_dir:
        candidates.append(os.path.join(cascade_dir, filename))
    candidates.append(filename)

    for path in candidates:
        if path and os.path.exists(path):
            cascade = cv2.CascadeClassifier(path)
            if not cascade.empty():
                return cascade
    return None


def load_face_cascade():
    return _load_haar_cascade("haarcascade_frontalface_default.xml")


def load_eye_cascade():
    return _load_haar_cascade("haarcascade_eye.xml")


@st.cache_resource(show_spinner=False)
def get_cached_face_cascade():
    return load_face_cascade()


@st.cache_resource(show_spinner=False)
def get_cached_eye_cascade():
    return load_eye_cascade()


def rotate_image_white_bg(img: np.ndarray, angle_deg: float) -> np.ndarray:
    h, w = img.shape[:2]
    M = cv2.getRotationMatrix2D((w / 2.0, h / 2.0), angle_deg, 1.0)
    return cv2.warpAffine(img, M, (w, h), flags=cv2.INTER_CUBIC, borderValue=(255, 255, 255))


def detect_inner_photo_rect(img: np.ndarray):
    """Chỉ bắt khung ảnh scan thực sự (hình chữ nhật 4 góc rõ ràng), tránh bắt nhầm vai/áo người."""
    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)

    edges = cv2.Canny(blur, 40, 120)
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (7, 7))
    closed = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, kernel, iterations=2)

    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    best_rect = None
    best_area = 0
    for c in contours:
        area = cv2.contourArea(c)
        ratio = area / float(max(w * h, 1))
        if not (0.25 < ratio < 0.90):
            continue

        peri = cv2.arcLength(c, True)
        approx = cv2.approxPolyDP(c, 0.03 * peri, True)
        if len(approx) != 4:
            continue

        x, y, bw, bh = cv2.boundingRect(approx)
        aspect = bw / float(max(bh, 1))
        rect_fill = area / float(max(bw * bh, 1))
        if 0.50 < aspect < 0.95 and rect_fill > 0.85 and area > best_area:
            best_area = area
            best_rect = (approx, (x, y, bw, bh))
    return best_rect


def trim_white_margins_strict(img: np.ndarray, border_thresh: int = 238, max_trim_ratio: float = 0.22) -> np.ndarray:
    """Cắt sát viền giấy trắng / chữ 'Kính...' dính ở mép ngoài sau khi tách khung ảnh."""
    h, w = img.shape[:2]
    if h < 80 or w < 60:
        return img

    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    max_t_h = int(h * max_trim_ratio)
    max_t_w = int(w * max_trim_ratio)

    top = 0
    while top < max_t_h and float(np.mean(gray[top, :])) > border_thresh:
        top += 1

    bottom = h
    while (h - bottom) < max_t_h and float(np.mean(gray[bottom - 1, :])) > border_thresh:
        bottom -= 1

    left = 0
    while left < max_t_w and float(np.mean(gray[:, left])) > border_thresh:
        left += 1

    right = w
    while (w - right) < max_t_w and float(np.mean(gray[:, right - 1])) > border_thresh:
        right -= 1

    bottom_search_start = int(h * 0.82)
    for y in range(bottom_search_start, h):
        row_dark = float(np.mean(gray[y, :] < 120))
        if row_dark > 0.08:
            if y > int(h * 0.86) and float(np.mean(gray[y - 6:y - 2, :])) > 225:
                bottom = min(bottom, y - 2)
                break

    if (right - left) > int(w * 0.65) and (bottom - top) > int(h * 0.65):
        return img[top:bottom, left:right]
    return img


def auto_straighten_and_crop(
    pil_img: Image.Image,
    target_w_px=584,
    target_h_px=892,
    auto_trim_scan=True,
    auto_straighten_eyes=False,
    face_center=True,
    face_scale=2.38,
    smart_straight_only=True,
    face_offset_x=0.0
):
    work_img = pil_img.convert("RGB")
    if max(work_img.size) > MAX_IMAGE_SIDE:
        work_img = work_img.copy()
        work_img.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE), Image.Resampling.LANCZOS)

    img = cv2.cvtColor(np.array(work_img), cv2.COLOR_RGB2BGR)
    h, w = img.shape[:2]
    mode_parts = []

    # 1. Cắt viền scan (KHÔNG xoay theo contour vai/áo)
    if auto_trim_scan:
        found = detect_inner_photo_rect(img)
        if found is not None:
            _, (x, y, bw, bh) = found
            pad_x = int(bw * 0.01)
            pad_y = int(bh * 0.01)
            x1 = max(0, x + pad_x)
            y1 = max(0, y + pad_y)
            x2 = min(w, x + bw - pad_x)
            y2 = min(h, y + bh - pad_y)
            if (x2 - x1) > 60 and (y2 - y1) > 60:
                img = img[y1:y2, x1:x2]
                mode_parts.append("cắt khung")

        img = trim_white_margins_strict(img)

    ch, cw = img.shape[:2]
    target_ratio = target_w_px / float(target_h_px)
    cropped = None

    # 2. Nhận diện khuôn mặt + nắn nghiêng theo 2 mắt (chỉ khi bật & lệch nhẹ 1.5° - 10°)
    if face_center:
        face_cascade = get_cached_face_cascade()
        eye_cascade = get_cached_eye_cascade()
        if face_cascade is not None:
            f_gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
            faces = face_cascade.detectMultiScale(
                f_gray,
                scaleFactor=1.1,
                minNeighbors=4,
                minSize=(int(cw * 0.12), int(ch * 0.12))
            )
            if len(faces) > 0:
                fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])

                if auto_straighten_eyes and eye_cascade is not None:
                    roi_gray = f_gray[fy:fy + int(fh * 0.65), fx:fx + fw]
                    eyes = eye_cascade.detectMultiScale(roi_gray, scaleFactor=1.1, minNeighbors=5)
                    if len(eyes) >= 2:
                        eyes = sorted(eyes, key=lambda e: e[2] * e[3], reverse=True)[:2]
                        e1, e2 = sorted(eyes, key=lambda e: e[0])
                        c1 = (fx + e1[0] + e1[2] / 2.0, fy + e1[1] + e1[3] / 2.0)
                        c2 = (fx + e2[0] + e2[2] / 2.0, fy + e2[1] + e2[3] / 2.0)
                        dx = c2[0] - c1[0]
                        dy = c2[1] - c1[1]
                        if dx > fw * 0.2:
                            skew = np.degrees(np.arctan2(dy, dx))
                            min_angle = 1.5 if smart_straight_only else 0.6
                            if min_angle <= abs(skew) <= 10.0:
                                img = rotate_image_white_bg(img, skew)
                                mode_parts.append(f"nắn mắt {skew:+.1f}°")
                                f_gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                                faces2 = face_cascade.detectMultiScale(
                                    f_gray,
                                    scaleFactor=1.1,
                                    minNeighbors=4,
                                    minSize=(int(cw * 0.12), int(ch * 0.12))
                                )
                                if len(faces2) > 0:
                                    fx, fy, fw, fh = max(faces2, key=lambda f: f[2] * f[3])

                face_cx = fx + fw / 2.0
                face_cy = fy + fh * 0.45

                ideal_h = int(fh * face_scale)
                ideal_w = int(ideal_h * target_ratio)

                if ideal_w > cw or ideal_h > ch:
                    if cw / float(ch) > target_ratio:
                        crop_h = ch
                        crop_w = int(crop_h * target_ratio)
                    else:
                        crop_w = cw
                        crop_h = int(crop_w / target_ratio)
                else:
                    crop_w = ideal_w
                    crop_h = ideal_h

                x1 = int(np.clip(face_cx - crop_w / 2.0, 0, max(0, cw - crop_w)))
                y1 = int(np.clip(face_cy - crop_h * 0.42, 0, max(0, ch - crop_h)))
                cropped = img[y1:y1 + crop_h, x1:x1 + crop_w]
                mode_parts.append("căn mặt")

    # 3. Fallback khi không nhận diện được mặt: giữ đúng tỷ lệ, KHÔNG tự ý phóng to quá đà
    if cropped is None:
        if cw / float(ch) > target_ratio:
            crop_h = ch
            crop_w = int(crop_h * target_ratio)
        else:
            crop_w = cw
            crop_h = int(crop_w / target_ratio)

        x1 = int(np.clip((cw - crop_w) / 2.0, 0, max(0, cw - crop_w)))
        y1 = int(np.clip((ch - crop_h) / 2.0, 0, max(0, ch - crop_h)))
        cropped = img[y1:y1 + crop_h, x1:x1 + crop_w]
        mode_parts.append("cắt giữa giữ nguyên")

    resized = cv2.resize(cropped, (target_w_px, target_h_px), interpolation=cv2.INTER_LANCZOS4)

    # Dịch trực tiếp ảnh đầu ra: không phụ thuộc phần chiều ngang dư của ảnh gốc.
    if abs(float(face_offset_x)) > 0.001:
        shift_px = int(round((float(face_offset_x) / 100.0) * target_w_px))
        if shift_px != 0:
            M = np.float32([[1, 0, shift_px], [0, 1, 0]])
            resized = cv2.warpAffine(
                resized, M, (target_w_px, target_h_px),
                flags=cv2.INTER_CUBIC,
                borderMode=cv2.BORDER_CONSTANT,
                borderValue=(255, 255, 255)
            )
        mode_parts.append(f"căn ngang {face_offset_x:+.0f}%")

    label = ", ".join(mode_parts) if mode_parts else "giữ nguyên"
    return Image.fromarray(cv2.cvtColor(resized, cv2.COLOR_BGR2RGB)), label


@st.cache_data(show_spinner=False)
def cached_crop_image(
    img_bytes: bytes,
    target_w_px: int,
    target_h_px: int,
    auto_trim: bool,
    face_center: bool,
    smart_straight_only: bool,
    trim_border: bool,
    face_scale: float,
    face_offset_x: float
):
    pil = Image.open(io.BytesIO(img_bytes))
    out_pil, mode_label = auto_straighten_and_crop(
        pil,
        target_w_px=target_w_px,
        target_h_px=target_h_px,
        auto_trim_scan=trim_border,
        auto_straighten_eyes=auto_trim,
        face_center=face_center,
        face_scale=face_scale,
        smart_straight_only=smart_straight_only,
        face_offset_x=face_offset_x,
    )
    buf = io.BytesIO()
    out_pil.save(buf, format="JPEG", quality=92)
    return buf.getvalue(), mode_label


# ==========================================
# 3. ĐỌC FILE EXCEL & DOCX MẪU PHÙ HIỆU GIÁO VIÊN
# ==========================================
def load_person_excel(excel_bytes: bytes, sheet_name: str, default_course: str = "CE-16") -> pd.DataFrame:
    df_raw = pd.read_excel(io.BytesIO(excel_bytes), sheet_name=sheet_name, header=None)
    header_row = 0
    for idx, row in df_raw.iterrows():
        row_str = " ".join([str(v).lower() for v in row.values if pd.notna(v)])
        if "họ tên" in row_str or "họ và tên" in row_str:
            header_row = idx
            break

    df = pd.read_excel(io.BytesIO(excel_bytes), sheet_name=sheet_name, header=header_row)
    df.columns = [str(c).strip() for c in df.columns]

    name_col = None
    for c in df.columns:
        cl = c.lower()
        if "họ tên" in cl or "họ và tên" in cl:
            name_col = c
            break
    if not name_col:
        return pd.DataFrame()

    class_col = None
    for key in ["hạng đào tạo", "hạng dạy", "khóa học", "hạng", "khóa"]:
        for c in df.columns:
            if key in c.lower():
                class_col = c
                break
        if class_col:
            break

    result = pd.DataFrame()
    result["Họ và tên"] = df[name_col].dropna().astype(str).str.strip()
    result = result[result["Họ và tên"] != ""].copy()
    result["Họ và tên"] = result["Họ và tên"].str.upper()

    if class_col:
        raw_class = df.loc[result.index, class_col].fillna("").astype(str).str.strip()
        result["Hạng_Khóa"] = raw_class.apply(lambda v: clean_course_label(v, default_course))
    else:
        result["Hạng_Khóa"] = default_course

    result.reset_index(drop=True, inplace=True)
    return result


def parse_teacher_docx_template(
