import io
import os
import re
import unicodedata
import urllib.request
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

# ==========================================
# GIAO DIỆN CSS TỐI ƯU & HIỆN ĐẠI
# ==========================================
st.markdown("""
<style>
    .block-container {
        padding-top: 1.4rem;
        padding-bottom: 2.5rem;
    }
    .hero-banner {
        background: linear-gradient(135deg, #0f4c81 0%, #1d70b8 100%);
        color: #ffffff;
        padding: 1.15rem 1.5rem;
        border-radius: 14px;
        margin-bottom: 1.1rem;
        box-shadow: 0 4px 14px rgba(15, 76, 129, 0.16);
    }
    .hero-banner h1 {
        color: #ffffff !important;
        font-size: 1.65rem !important;
        margin: 0 !important;
        font-weight: 700 !important;
        letter-spacing: 0.3px;
    }
    .hero-banner p {
        color: #e6f0fa !important;
        margin: 0.3rem 0 0 0 !important;
        font-size: 0.92rem;
    }
    div[data-baseweb="tab-list"] {
        gap: 8px;
        border-bottom: 1px solid #e2e8f0;
        padding-bottom: 4px;
    }
    button[data-baseweb="tab"] {
        border-radius: 8px 8px 0 0;
        padding: 0.45rem 1rem !important;
        font-weight: 600 !important;
        font-size: 0.95rem !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] {
        background-color: #eff6ff !important;
        color: #0f4c81 !important;
        border-bottom: 2.5px solid #0f4c81 !important;
    }
    div[data-testid="stMetric"] {
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-radius: 10px;
        padding: 0.65rem 0.9rem;
    }
    div.stButton > button[kind="primary"] {
        border-radius: 10px;
        font-weight: 600;
        padding: 0.55rem 1.2rem;
        background-color: #0f4c81;
        border-color: #0f4c81;
    }
    div.stButton > button[kind="primary"]:hover {
        background-color: #165d9c;
        border-color: #165d9c;
    }
    div.stDownloadButton > button {
        border-radius: 10px;
        font-weight: 600;
        padding: 0.55rem 1.2rem;
    }
    div[data-testid="stCheckbox"] label p {
        white-space: normal !important;
        line-height: 1.35 !important;
    }
</style>
""", unsafe_allow_html=True)

MAX_IMAGE_SIDE = 1800
RANK_OPTIONS = ["B", "B1", "B2", "C", "C1", "D", "D1", "D2", "E", "FC", "FE"]
ROLE_OPTIONS = ["HỌC VIÊN", "GIÁO VIÊN"]

if "student_uploader_key" not in st.session_state:
    st.session_state["student_uploader_key"] = 0
if "teacher_uploader_key" not in st.session_state:
    st.session_state["teacher_uploader_key"] = 0
if "small_uploader_key" not in st.session_state:
    st.session_state["small_uploader_key"] = 0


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


def reset_small_tab():
    st.session_state["small_uploader_key"] += 1
    st.session_state.pop("small_docx_bytes", None)
    st.session_state.pop("small_docx_name", None)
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
# 2. TỰ ĐỘNG CẮT VIỀN SCAN, LÀM ĐẸP & CROP CHUẨN KHUNG ẢNH THẺ
# ==========================================
def _load_haar_cascade(filename: str):
    if not hasattr(cv2, "CascadeClassifier"):
        return None

    candidates = []
    data_obj = getattr(cv2, "data", None)
    cascade_dir = getattr(data_obj, "haarcascades", None) if data_obj is not None else None
    if cascade_dir:
        candidates.append(os.path.join(cascade_dir, filename))

    cv2_dir = os.path.dirname(cv2.__file__)
    candidates.append(os.path.join(cv2_dir, "data", filename))
    candidates.append(filename)

    for path in candidates:
        if path and os.path.exists(path):
            cascade = cv2.CascadeClassifier(path)
            if not cascade.empty():
                return cascade

    local_cache = os.path.join("/tmp", filename)
    if not os.path.exists(local_cache) or os.path.getsize(local_cache) < 10000:
        url = f"https://raw.githubusercontent.com/opencv/opencv/master/data/haarcascades/{filename}"
        try:
            urllib.request.urlretrieve(url, local_cache)
        except Exception:
            return None

    if os.path.exists(local_cache):
        cascade = cv2.CascadeClassifier(local_cache)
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


def trim_outer_scan_frame(img: np.ndarray, max_ratio: float = 0.22) -> np.ndarray:
    out = img
    for _ in range(2):
        h, w = out.shape[:2]
        if h < 100 or w < 80:
            break

        gray = cv2.cvtColor(out, cv2.COLOR_BGR2GRAY)
        max_h = int(h * max_ratio)
        max_w = int(w * max_ratio)

        def is_outer_junk(line: np.ndarray) -> bool:
            mean_val = float(np.mean(line))
            std_val = float(np.std(line))
            if mean_val > 242 and std_val < 16:
                return True
            if mean_val < 205 and float(np.mean(line < 175)) > 0.30:
                return True
            return False

        top = 0
        while top < max_h and is_outer_junk(gray[top, :]):
            top += 1

        bottom = h
        while (h - bottom) < max_h and is_outer_junk(gray[bottom - 1, :]):
            bottom -= 1

        left = 0
        while left < max_w and is_outer_junk(gray[:, left]):
            left += 1

        right = w
        while (w - right) < max_w and is_outer_junk(gray[:, right - 1]):
            right -= 1

        if top > 0:
            top = min(max_h, top + 2)
        if bottom < h:
            bottom = max(h - max_h, bottom - 2)
        if left > 0:
            left = min(max_w, left + 2)
        if right < w:
            right = max(w - max_w, right - 2)

        if (right - left) > int(w * 0.62) and (bottom - top) > int(h * 0.62):
            if top == 0 and bottom == h and left == 0 and right == w:
                break
            out = out[top:bottom, left:right]
        else:
            break
    return out


def detect_main_scanned_card(img: np.ndarray):
    h, w = img.shape[:2]
    img_area = float(max(w * h, 1))
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)

    edges_canny = cv2.Canny(blur, 20, 80)
    edges_adapt = cv2.adaptiveThreshold(
        blur, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY_INV, 15, 4
    )
    combined = cv2.bitwise_or(edges_canny, edges_adapt)

    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (7, 7))
    closed = cv2.morphologyEx(combined, cv2.MORPH_CLOSE, kernel, iterations=2)

    contours, _ = cv2.findContours(closed, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
    best = None
    best_score = -1.0

    for c in contours:
        area = cv2.contourArea(c)
        ratio = area / img_area
        if not (0.28 < ratio < 0.88):
            continue

        rect = cv2.minAreaRect(c)
        (rcx, rcy), (rw, rh), angle = rect
        if rw < 50 or rh < 50:
            continue

        w_box, h_box = (rw, rh) if rw < rh else (rh, rw)
        aspect = w_box / float(max(h_box, 1))
        if not (0.55 < aspect < 0.90):
            continue

        rect_area = rw * rh
        fill_ratio = area / float(max(rect_area, 1))
        if fill_ratio < 0.78:
            continue

        dist_center = np.hypot((rcx - w / 2.0) / w, (rcy - h / 2.0) / h)
        score = ratio - 0.5 * dist_center
        if score > best_score:
            best_score = score
            skew = angle if rw < rh else angle + 90
            if skew > 45:
                skew -= 90
            elif skew < -45:
                skew += 90
            best = (rect, skew, cv2.boundingRect(c))
    return best


def enhance_scan_image(
    img_bgr: np.ndarray,
    auto_balance: bool = False,
    sharpen: bool = False,
    brightness: int = 0,
    contrast: float = 1.0
) -> np.ndarray:
    """Làm đẹp ảnh scan nhẹ nhàng bằng OpenCV thuần (không nặng máy)."""
    out = img_bgr

    if auto_balance:
        # Cân bằng trắng & tương phản nhẹ trên kênh L (LAB) để cứu ảnh lóa/nhạt
        lab = cv2.cvtColor(out, cv2.COLOR_BGR2LAB)
        l, a, b = cv2.split(lab)
        clahe = cv2.createCLAHE(clipLimit=1.4, tileGridSize=(8, 8))
        l = clahe.apply(l)
        out = cv2.cvtColor(cv2.merge((l, a, b)), cv2.COLOR_LAB2BGR)

    if abs(brightness) > 0 or abs(contrast - 1.0) > 0.01:
        out = cv2.convertScaleAbs(out, alpha=float(contrast), beta=float(brightness))

    if sharpen:
        # Unsharp Mask nhẹ giúp mắt, tóc rõ hơn khi in thẻ nhỏ
        blur = cv2.GaussianBlur(out, (0, 0), sigmaX=1.2)
        out = cv2.addWeighted(out, 1.35, blur, -0.35, 0)

    return out


def auto_straighten_and_crop(
    pil_img: Image.Image,
    target_w_px=584,
    target_h_px=876,
    auto_trim_scan=True,
    auto_straighten_eyes=False,
    face_center=True,
    face_scale=2.45,
    smart_straight_only=True,
    face_offset_x=0.0,
    extra_trim_border=False,
    face_offset_y=0.0,
    auto_balance=False,
    sharpen=False,
    brightness=0,
    contrast=1.0
):
    work_img = pil_img.convert("RGB")
    if max(work_img.size) > MAX_IMAGE_SIDE:
        work_img = work_img.copy()
        work_img.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE), Image.Resampling.LANCZOS)

    img = cv2.cvtColor(np.array(work_img), cv2.COLOR_RGB2BGR)
    mode_parts = []

    if auto_trim_scan:
        found = detect_main_scanned_card(img)
        if found is not None:
            rect, skew, (bx, by, bw, bh) = found
            if 1.0 <= abs(skew) <= 15.0:
                img = rotate_image_white_bg(img, skew)
                mode_parts.append(f"nắn khung {skew:+.1f}°")
                found2 = detect_main_scanned_card(img)
                if found2 is not None:
                    _, _, (bx, by, bw, bh) = found2

            pad_x = int(bw * 0.025)
            pad_y = int(bh * 0.025)
            x1 = max(0, bx + pad_x)
            y1 = max(0, by + pad_y)
            x2 = min(img.shape[1], bx + bw - pad_x)
            y2 = min(img.shape[0], by + bh - pad_y)
            if (x2 - x1) > 80 and (y2 - y1) > 80:
                img = img[y1:y2, x1:x2]
                mode_parts.append("cắt khung scan")

            img = trim_outer_scan_frame(img, max_ratio=0.10)

    if extra_trim_border:
        eh, ew = img.shape[:2]
        px = int(ew * 0.02)
        py = int(eh * 0.02)
        if ew - 2 * px > 80 and eh - 2 * py > 80:
            img = img[py:eh - py, px:ew - px]
            mode_parts.append("gọt viền đen")

    ch, cw = img.shape[:2]
    target_ratio = target_w_px / float(target_h_px)
    cropped = None

    if face_center:
        face_cascade = get_cached_face_cascade()
        eye_cascade = get_cached_eye_cascade()
        if face_cascade is not None:
            f_gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
            faces = face_cascade.detectMultiScale(
                f_gray,
                scaleFactor=1.08,
                minNeighbors=3,
                minSize=(int(cw * 0.14), int(ch * 0.14))
            )
            if len(faces) == 0:
                faces = face_cascade.detectMultiScale(
                    f_gray,
                    scaleFactor=1.05,
                    minNeighbors=2,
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
                            skew_eye = np.degrees(np.arctan2(dy, dx))
                            min_angle = 1.5 if smart_straight_only else 0.6
                            if min_angle <= abs(skew_eye) <= 10.0:
                                img = rotate_image_white_bg(img, skew_eye)
                                mode_parts.append(f"nắn mắt {skew_eye:+.1f}°")
                                f_gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                                faces2 = face_cascade.detectMultiScale(
                                    f_gray,
                                    scaleFactor=1.08,
                                    minNeighbors=3,
                                    minSize=(int(cw * 0.14), int(ch * 0.14))
                                )
                                if len(faces2) > 0:
                                    fx, fy, fw, fh = max(faces2, key=lambda f: f[2] * f[3])

                face_cx = fx + fw / 2.0
                face_cy = fy + fh * 0.45

                crop_h = int(fh * face_scale)
                crop_w = int(crop_h * target_ratio)

                x1 = int(round(face_cx - crop_w / 2.0))
                # face_offset_y (%): dương = hạ mặt xuống (thêm khoảng trống trên đỉnh đầu)
                y_anchor = 0.44 + (float(face_offset_y) / 100.0)
                y1 = int(round(face_cy - crop_h * y_anchor))
                x2 = x1 + crop_w
                y2 = y1 + crop_h

                pad_left = max(0, -x1)
                pad_top = max(0, -y1)
                pad_right = max(0, x2 - cw)
                pad_bottom = max(0, y2 - ch)

                if pad_left or pad_top or pad_right or pad_bottom:
                    padded = cv2.copyMakeBorder(
                        img, pad_top, pad_bottom, pad_left, pad_right,
                        borderType=cv2.BORDER_CONSTANT,
                        value=(255, 255, 255)
                    )
                    cropped = padded[y1 + pad_top:y2 + pad_top, x1 + pad_left:x2 + pad_left]
                else:
                    cropped = img[y1:y2, x1:x2]
                mode_parts.append("căn mặt")
        else:
            mode_parts.append("thiếu model mặt")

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

    if auto_balance or sharpen or abs(brightness) > 0 or abs(contrast - 1.0) > 0.01:
        resized = enhance_scan_image(
            resized,
            auto_balance=auto_balance,
            sharpen=sharpen,
            brightness=brightness,
            contrast=contrast
        )
        if auto_balance:
            mode_parts.append("cân bằng sáng")
        if sharpen:
            mode_parts.append("tăng nét")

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
    face_offset_x: float,
    extra_trim_border: bool = False,
    face_offset_y: float = 0.0,
    auto_balance: bool = False,
    sharpen: bool = False,
    brightness: int = 0,
    contrast: float = 1.0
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
        extra_trim_border=extra_trim_border,
        face_offset_y=face_offset_y,
        auto_balance=auto_balance,
        sharpen=sharpen,
        brightness=brightness,
        contrast=contrast,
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


def parse_teacher_docx_template(docx_bytes: bytes) -> list:
    """Trích danh sách (tên, hạng, ảnh) từ file .docx mẫu phù hiệu giáo viên."""
    doc = docx.Document(io.BytesIO(docx_bytes))
    rel_map = {
        rel.rId: rel.target_part.blob
        for rel in doc.part.rels.values()
        if "image" in str(rel.reltype)
    }

    extracted = []
    for table in doc.tables:
        for row in table.rows:
            row_texts = []
            row_imgs = []
            for cell in row.cells:
                txt = " ".join(
                    p.text.strip() for p in cell.paragraphs if p.text and p.text.strip()
                )
                if txt:
                    row_texts.append(txt)
                for blip in cell._tc.xpath(".//*[local-name()='blip']"):
                    rid = blip.get(qn("r:embed"))
                    if rid and rid in rel_map:
                        row_imgs.append(rel_map[rid])

            joined = " | ".join(row_texts)
            if "GIÁO VIÊN DẠY LÁI XE" not in joined.upper():
                continue

            if re.search(r"\bBỎ\b", joined.upper()) and not row_imgs:
                continue

            name_val = ""
            course_val = "B2"
            for t in row_texts:
                tu = t.strip().upper()
                if "TRUNG TÂM" in tu or "NGUYỄN TRÌNH" in tu or "GIÁO VIÊN DẠY LÁI XE" in tu:
                    continue
                m_rank = re.search(r"(?:DẠY|HỌC)\s+LÁI\s+XE\s+HẠNG\s*[:\-]?\s*([A-Z0-9]+)", tu)
                if m_rank:
                    course_val = m_rank.group(1).strip()
                elif not name_val and tu != "BỎ":
                    name_val = re.sub(r"\s+", " ", tu)

            if name_val:
                extracted.append({
                    "name": name_val,
                    "course": course_val,
                    "image_bytes": row_imgs[0] if row_imgs else None,
                    "file": "(Từ file .docx mẫu)"
                })
    return extracted


# ==========================================
# 4. TẠO FILE WORD (DOCX) CỐ ĐỊNH KHUNG & KHỚP TỶ LỆ ẢNH
# ==========================================
def cm_to_dxa(cm_val: float) -> int:
    return int(round(cm_val * 566.929))


def set_fixed_table_layout(table, col_widths_cm: list):
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblW")):
        tblPr.remove(old)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(sum(cm_to_dxa(w) for w in col_widths_cm)))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    for old in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(old)
    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    for old in tblPr.findall(qn("w:tblCellMar")):
        tblPr.remove(old)
    tblCellMar = OxmlElement("w:tblCellMar")
    for m in ("top", "bottom", "left", "right"):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), "0")
        node.set(qn("w:type"), "dxa")
        tblCellMar.append(node)
    tblPr.append(tblCellMar)

    tblGrid = table._tbl.tblGrid
    for child in list(tblGrid):
        tblGrid.remove(child)
    for w in col_widths_cm:
        gridCol = OxmlElement("w:gridCol")
        gridCol.set(qn("w:w"), str(cm_to_dxa(w)))
        tblGrid.append(gridCol)


def set_cell_width_dxa(cell, width_cm: float):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcW")):
        tcPr.remove(old)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(cm_to_dxa(width_cm)))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)


def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcBorders")):
        tcPr.remove(old)
    tcBorders = OxmlElement("w:tcBorders")
    tcPr.append(tcBorders)
    for edge in ("top", "left", "bottom", "right"):
        edge_data = kwargs.get(edge)
        if edge_data:
            tag = f"w:{edge}"
            element = OxmlElement(tag)
            tcBorders.append(element)
            for key in ["sz", "val", "color", "space"]:
                if key in edge_data:
                    element.set(qn(f"w:{key}"), str(edge_data[key]))


def set_cell_fill(cell, hex_color: str = "FFFFFF"):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def set_cell_margins(cell, top=0, bottom=0, left=0, right=0):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_exact_row_height(row, height_cm: float):
    trPr = row._tr.get_or_add_trPr()
    for old in trPr.findall(qn("w:trHeight")):
        trPr.remove(old)
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(cm_to_dxa(height_cm)))
    trHeight.set(qn("w:hRule"), "exact")
    trPr.append(trHeight)


def set_paragraph_keep_with_next(paragraph, keep_next=True, keep_together=True):
    pPr = paragraph._p.get_or_add_pPr()
    if keep_next and pPr.find(qn("w:keepNext")) is None:
        pPr.append(OxmlElement("w:keepNext"))
    if keep_together and pPr.find(qn("w:keepLines")) is None:
        pPr.append(OxmlElement("w:keepLines"))


def get_layout_params(layout_mode: str = "student"):
    # Giữ nguyên 100% cỡ thẻ lớn vừa túi nhựa 100mm: rộng 9.306 cm, cao 5.816 cm
    return dict(
        top_margin=1.0,
        bottom_margin=1.0,
        left_margin=1.0,
        right_margin=1.0,
        img_cell_w=3.055,
        txt_cell_w=6.251,
        gap_w=0.388,
        head_h=1.228,
        body_h=4.588,
        pic_w=3.037,
        pic_h=4.556,
        gap_row_h=0.0,
        header_font_pt=10.0,
        header_bold=False,
        role_font_pt=15.0,
        name_font_pt=16.0,
        course_font_pt=13.5,
        txt_pad=dict(top=0, bottom=0, left=0, right=0),
        img_pad=dict(top=0, bottom=0, left=0, right=0),
        target_w_px=584,
        target_h_px=876,
    )


def get_small_layout_params(card_w_cm: float, card_h_cm: float, gap_w_cm: float = 0.388):
    """Tự động tính tỷ lệ ô ảnh, chữ và khung cho thẻ nhỏ."""
    base_w = 9.306
    base_h = 5.816
    sf = min(card_w_cm / base_w, card_h_cm / base_h)

    img_cell_w = round(card_w_cm * (3.055 / base_w), 3)
    txt_cell_w = round(card_w_cm - img_cell_w, 3)
    head_h = round(card_h_cm * (1.228 / base_h), 3)
    body_h = round(card_h_cm - head_h, 3)
    pic_w = round(max(1.5, img_cell_w - 0.025), 3)
    pic_h = round(max(2.0, body_h - 0.032), 3)

    return dict(
        top_margin=1.0,
        bottom_margin=1.0,
        left_margin=1.0,
        right_margin=1.0,
        img_cell_w=img_cell_w,
        txt_cell_w=txt_cell_w,
        gap_w=gap_w_cm,
        head_h=head_h,
        body_h=body_h,
        pic_w=pic_w,
        pic_h=pic_h,
        gap_row_h=0.0,
        header_font_pt=round(max(7.0, 10.0 * sf), 1),
        header_bold=False,
        role_font_pt=round(max(10.0, 15.0 * sf), 1),
        name_font_pt=round(max(11.0, 16.0 * sf), 1),
        course_font_pt=round(max(9.5, 13.5 * sf), 1),
        txt_pad=dict(top=0, bottom=0, left=0, right=0),
        img_pad=dict(top=0, bottom=0, left=0, right=0),
        target_w_px=584,
        target_h_px=876,
    )


def build_cards_docx(
    cards_data: list,
    course_override: str = "",
    role_title: str = "HỌC VIÊN TẬP LÁI XE",
    rank_prefix: str = "TẬP LÁI XE HẠNG:",
    default_course: str = "CE-16",
    layout_mode: str = "student",
    custom_params: dict = None
) -> bytes:
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)

    p = custom_params if custom_params is not None else get_layout_params(layout_mode)
    sec.top_margin = Cm(p["top_margin"])
    sec.bottom_margin = Cm(p["bottom_margin"])
    sec.left_margin = Cm(p["left_margin"])
    sec.right_margin = Cm(p["right_margin"])

    img_cell_w = p["img_cell_w"]
    txt_cell_w = p["txt_cell_w"]
    gap_w = p["gap_w"]
    head_h = p["head_h"]
    body_h = p["body_h"]
    pic_w = p["pic_w"]
    pic_h = p["pic_h"]
    gap_row_h = p["gap_row_h"]
    header_font_pt = p["header_font_pt"]
    header_bold = p["header_bold"]
    role_font_pt = p["role_font_pt"]
    txt_pad = p["txt_pad"]
    img_pad = p["img_pad"]

    card_w = img_cell_w + txt_cell_w
    b_solid = {"sz": 8, "val": "single", "color": "000000", "space": 0}
    b_none = {"sz": 0, "val": "none", "color": "auto", "space": 0}

    normal_style = doc.styles["Normal"]
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(0)

    for i in range(0, len(cards_data), 2):
        table = doc.add_table(rows=2, cols=5)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_fixed_table_layout(table, [img_cell_w, txt_cell_w, gap_w, img_cell_w, txt_cell_w])

        r_head = table.rows[0]
        r_body = table.rows[1]
        prevent_row_split(r_head)
        prevent_row_split(r_body)
        set_exact_row_height(r_head, head_h)
        set_exact_row_height(r_body, body_h)

        for cell_mid in (r_head.cells[2], r_body.cells[2]):
            set_cell_width_dxa(cell_mid, gap_w)
            set_cell_border(cell_mid, top=b_none, bottom=b_none, left=b_none, right=b_none)

        for pair_idx, start_col in enumerate([0, 3]):
            item_idx = i + pair_idx
            c_h_left = r_head.cells[start_col]
            c_h_right = r_head.cells[start_col + 1]
            c_img = r_body.cells[start_col]
            c_txt = r_body.cells[start_col + 1]

            if item_idx >= len(cards_data):
                set_cell_width_dxa(c_h_left, img_cell_w)
                set_cell_width_dxa(c_h_right, txt_cell_w)
                set_cell_width_dxa(c_img, img_cell_w)
                set_cell_width_dxa(c_txt, txt_cell_w)
                for c_empty in (c_h_left, c_h_right, c_img, c_txt):
                    set_cell_border(c_empty, top=b_none, bottom=b_none, left=b_none, right=b_none)
                continue

            c_head = c_h_left.merge(c_h_right)
            set_cell_width_dxa(c_head, card_w)
            set_cell_width_dxa(c_img, img_cell_w)
            set_cell_width_dxa(c_txt, txt_cell_w)

            student = cards_data[item_idx]
            full_name = student["name"]
            item_role_title = student.get("role_title") or role_title
            item_rank_prefix = student.get("rank_prefix") or rank_prefix
            hang_text = (
                clean_course_label(course_override, default_course)
                if course_override.strip()
                else clean_course_label(student["course"], default_course)
            )

            set_cell_border(c_head, top=b_solid, left=b_solid, right=b_solid, bottom=b_solid)
            set_cell_fill(c_head, "FFFFFF")
            set_cell_margins(c_head, top=0, bottom=0, left=0, right=0)
            c_head.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p1 = c_head.paragraphs[0]
            p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p1.paragraph_format.space_before = Pt(0)
            p1.paragraph_format.space_after = Pt(0)
            p1.paragraph_format.line_spacing = 1.0
            set_paragraph_keep_with_next(p1, keep_next=True, keep_together=True)
            r1 = p1.add_run("TRUNG TÂM GDNN VÀ SHLX")
            r1.font.name = "Times New Roman"
            r1.font.size = Pt(header_font_pt)
            r1.bold = header_bold

            p2 = c_head.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p2.paragraph_format.space_before = Pt(0)
            p2.paragraph_format.space_after = Pt(0)
            p2.paragraph_format.line_spacing = 1.0
            set_paragraph_keep_with_next(p2, keep_next=True, keep_together=True)
            r2 = p2.add_run("NGUYỄN TRÌNH")
            r2.font.name = "Times New Roman"
            r2.font.size = Pt(header_font_pt)
            r2.bold = header_bold

            set_cell_border(c_img, top=b_solid, left=b_solid, bottom=b_solid, right=b_solid)
            set_cell_fill(c_img, "FFFFFF")
            set_cell_margins(c_img, **img_pad)
            c_img.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p_img = c_img.paragraphs[0]
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(0)
            p_img.paragraph_format.space_after = Pt(0)
            p_img.paragraph_format.line_spacing = 1.0
            set_paragraph_keep_with_next(p_img, keep_next=False, keep_together=True)
            if student.get("image_bytes"):
                p_img.add_run().add_picture(
                    io.BytesIO(student["image_bytes"]),
                    width=Cm(pic_w),
                    height=Cm(pic_h)
                )
            else:
                r_noimg = p_img.add_run("(Chưa có ảnh)")
                r_noimg.font.size = Pt(9)
                r_noimg.italic = True

            set_cell_border(c_txt, top=b_solid, left=b_solid, bottom=b_solid, right=b_solid)
            set_cell_fill(c_txt, "FFFFFF")
            set_cell_margins(c_txt, **txt_pad)
            c_txt.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p_t1 = c_txt.paragraphs[0]
            p_t1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t1.paragraph_format.space_before = Pt(2.95)
            p_t1.paragraph_format.space_after = Pt(0)
            p_t1.paragraph_format.line_spacing = 1.0
            set_paragraph_keep_with_next(p_t1, keep_next=True, keep_together=True)
            rt1 = p_t1.add_run(item_role_title)
            rt1.font.name = "Times New Roman"
            rt1.font.size = Pt(role_font_pt)
            rt1.bold = True

            name_font_pt = p["name_font_pt"]
            p_t2 = c_txt.add_paragraph()
            p_t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t2.paragraph_format.space_before = Pt(0)
            p_t2.paragraph_format.space_after = Pt(0)
            p_t2.paragraph_format.line_spacing = 1.0
            set_paragraph_keep_with_next(p_t2, keep_next=True, keep_together=True)
            rt2 = p_t2.add_run(full_name)
            rt2.font.name = "Times New Roman"
            rt2.font.size = Pt(name_font_pt)
            rt2.bold = True
            rt2.font.color.rgb = RGBColor(0, 0, 0)

            hang_full = f"{item_rank_prefix} {hang_text}"
            hang_font_pt = p["course_font_pt"]
            p_t3 = c_txt.add_paragraph()
            p_t3.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t3.paragraph_format.space_before = Pt(0)
            p_t3.paragraph_format.space_after = Pt(0)
            set_paragraph_keep_with_next(p_t3, keep_next=False, keep_together=True)
            rt3 = p_t3.add_run(hang_full)
            rt3.font.name = "Times New Roman"
            rt3.font.size = Pt(hang_font_pt)
            rt3.bold = True

        if layout_mode == "teacher" and gap_row_h > 0:
            r_gap = table.add_row()
            set_exact_row_height(r_gap, gap_row_h)
            for col_i, w_val in enumerate([img_cell_w, txt_cell_w, gap_w, img_cell_w, txt_cell_w]):
                set_cell_width_dxa(r_gap.cells[col_i], w_val)
                set_cell_border(r_gap.cells[col_i], top=b_none, bottom=b_none, left=b_none, right=b_none)
        else:
            p_spacer = doc.add_paragraph()
            p_spacer.paragraph_format.space_before = Pt(0)
            p_spacer.paragraph_format.space_after = Pt(8)
            p_spacer.paragraph_format.line_spacing = 1.0
            r_sp = p_spacer.add_run()
            r_sp.font.size = Pt(2)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def parse_uploaded_images(uploaded_files) -> tuple:
    exact_map = {}
    no_accent_map = {}
    if not uploaded_files:
        return exact_map, no_accent_map

    for uf in uploaded_files:
        raw_bytes = uf.getvalue()
        if uf.name.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(raw_bytes)) as z:
                for zname in z.namelist():
                    if zname.lower().endswith((".jpg", ".jpeg", ".png", ".webp")) and not os.path.basename(zname).startswith("."):
                        base_name = os.path.basename(zname)
                        norm = normalize_name(base_name)
                        zbytes = z.read(zname)
                        exact_map[norm] = (base_name, zbytes)
                        no_accent_map[remove_accents(norm)] = (base_name, zbytes)
        else:
            norm = normalize_name(uf.name)
            exact_map[norm] = (uf.name, raw_bytes)
            no_accent_map[remove_accents(norm)] = (uf.name, raw_bytes)
    return exact_map, no_accent_map


# ==========================================
# 5. GIAO DIỆN STREAMLIT (GIỮ NGUYÊN 3 TAB CŨ)
# ==========================================
st.markdown("""
<div class="hero-banner">
    <h1>🪪 TẠO THẺ HỌC VIÊN &amp; GIÁO VIÊN TỰ ĐỘNG</h1>
    <p>Trung tâm GDNN và SHLX Nguyễn Trình • Tự cắt viền scan, căn mặt đều &amp; xuất file Word chuẩn khung in</p>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.header("⚙️ Cấu hình xử lý ảnh")
    if get_cached_face_cascade() is None:
        st.warning("⚠️ Không tải được bộ nhận diện khuôn mặt Haar Cascade trên server (kiểm tra `opencv-python-headless==4.10.0.84` trong `requirements.txt`).")

    # ---- GIỮ NGUYÊN 100% CÁC MỤC CŨ ----
    trim_border = st.checkbox("Tự cắt viền trắng / mép scan", value=True)
    smart_straight_only = st.checkbox(
        "Chỉ nắn khi mắt nghiêng rõ (bỏ qua ảnh đã ngay)",
        value=True
    )
    auto_trim = st.checkbox("Tự động nắn độ nghiêng theo 2 mắt (tắt = không xoay)", value=False)
    face_center = st.checkbox("Tự động căn khuôn mặt đều nhau", value=True)
    face_scale = st.slider(
        "Độ zoom khuôn mặt (kéo về trái = phóng to)",
        min_value=1.60,
        max_value=3.40,
        value=2.45,
        step=0.05,
        key="face_zoom_slider",
        help="Giá trị nhỏ: ảnh cắt gần mặt hơn, khuôn mặt lớn hơn. Giá trị lớn: lấy rộng hơn."
    )
    st.caption("Căn ngang được chỉnh riêng cho từng ảnh ở phần xem trước. Mặc định 0 nên ảnh đã ngay sẽ không bị dịch.")

    # ---- CHỈ THÊM MỚI (TÙY CHỌN TỐI ƯU ẢNH SCAN) ----
    st.divider()
    st.markdown("**✨ Tối ưu thêm cho ảnh scan**")
    extra_trim_border = st.checkbox(
        "Gọt thêm viền đen / bóng mép sau khi cắt",
        value=False,
        help="Gọt sâu thêm 2% mỗi cạnh để loại bỏ vạch đen mảnh hoặc bóng xám từ máy scan."
    )
    auto_balance = st.checkbox(
        "Tự cân bằng sáng & tương phản nhẹ",
        value=False,
        help="Giúp ảnh scan bị lóa sáng hoặc nhạt màu rõ và đều hơn."
    )
    sharpen_img = st.checkbox(
        "Tăng độ nét nhẹ (Unsharp Mask)",
        value=False,
        help="Giúp mắt, tóc và đường nét rõ hơn khi in ra thẻ."
    )
    face_offset_y = st.slider(
        "Vị trí khuôn mặt dọc (lên / xuống)",
        min_value=-10,
        max_value=10,
        value=0,
        step=1,
        key="face_offset_y_slider",
        help="0 = mặc định. Kéo sang phải (+) để hạ mặt xuống (thêm khoảng trống trên đỉnh đầu)."
    )
    brightness_val = st.slider(
        "Độ sáng thủ công",
        min_value=-40,
        max_value=40,
        value=0,
        step=2,
        key="brightness_slider"
    )
    contrast_val = st.slider(
        "Độ tương phản thủ công",
        min_value=0.70,
        max_value=1.40,
        value=1.00,
        step=0.05,
        key="contrast_slider"
    )

    crop_settings = (
        face_scale, face_center, auto_trim, trim_border, smart_straight_only,
        extra_trim_border, face_offset_y, auto_balance, sharpen_img,
        brightness_val, contrast_val
    )
    if st.session_state.get("_last_crop_settings") != crop_settings:
        st.session_state["_last_crop_settings"] = crop_settings
        st.session_state.pop("student_docx_bytes", None)
        st.session_state.pop("student_docx_name", None)
        st.session_state.pop("teacher_docx_bytes", None)
        st.session_state.pop("teacher_docx_name", None)
        st.session_state.pop("small_docx_bytes", None)
        st.session_state.pop("small_docx_name", None)

s_layout = get_layout_params("student")
t_layout = get_layout_params("teacher")

tab_hoc_vien, tab_giao_vien, tab_the_nho, tab_cong_cu_anh, tab_danh_gia_anh = st.tabs([
    "🎓 Thẻ Học Viên (Lớn)",
    "🪪 Thẻ Giáo Viên (Lớn)",
    "🔹 In Thẻ Nhỏ",
    "🧰 Công cụ ảnh bổ sung",
    "🔎 Đánh giá & duyệt ảnh"
])

# ------------------------------------------
# TAB 1: THẺ HỌC VIÊN (GIỮ NGUYÊN CỠ LỚN)
# ------------------------------------------
with tab_hoc_vien:
    c_h1, c_h2 = st.columns([4, 1])
    with c_h1:
        st.subheader("In thẻ học viên tập lái xe")
    with c_h2:
        st.button("🔄 Làm mới tab Học viên", on_click=reset_student_tab, use_container_width=True)

    col_s_cfg1, col_s_cfg2 = st.columns(2)
    with col_s_cfg1:
        student_course_override = st.text_input(
            "Tên Hạng / Khóa in trên thẻ học viên (Để trống = tự lấy theo bảng/Excel)",
            value="",
            placeholder="Ví dụ: CE-16 hoặc B01-K19",
            key="student_course_override"
        )
    with col_s_cfg2:
        student_only_matched = st.checkbox("Chỉ xuất học viên đã có ảnh", value=False, key="student_only_matched")

    student_source_mode = st.radio(
        "Nguồn danh sách học viên:",
        ["File Excel (.xlsx, .xls)", "Nhập / sửa tay nhanh"],
        horizontal=True,
        key="student_source_mode"
    )

    selected_sheet = None
    df_students = pd.DataFrame()
    student_uploads = None

    if student_source_mode == "File Excel (.xlsx, .xls)":
        col1, col2 = st.columns(2)
        with col1:
            st.markdown("**1️⃣ Tải danh sách Excel học viên**")
            excel_file = st.file_uploader(
                "Chọn file Excel (.xlsx, .xls)",
                type=["xlsx", "xls"],
                key=f"student_excel_{st.session_state['student_uploader_key']}"
            )
            if excel_file:
                excel_bytes = excel_file.getvalue()
                xls = pd.ExcelFile(io.BytesIO(excel_bytes))
                default_idx = 0
                for idx, s in enumerate(xls.sheet_names):
                    if s.lower() in ["danh_sach", "phan_cong_gv"]:
                        default_idx = idx
                        break
                selected_sheet = st.selectbox("Chọn Sheet danh sách:", xls.sheet_names, index=default_idx, key="student_sheet")
                df_students = load_person_excel(excel_bytes, selected_sheet, default_course="CE-16")
                st.success(f"Đã đọc được **{len(df_students)}** học viên từ sheet `{selected_sheet}`.")

        with col2:
            st.markdown("**2️⃣ Tải thư mục ảnh học viên**")
            student_uploads = st.file_uploader(
                "Chọn nhiều file ảnh (JPG, PNG, WEBP) hoặc 1 file ZIP",
                type=["jpg", "jpeg", "png", "webp", "zip"],
                accept_multiple_files=True,
                key=f"student_imgs_{st.session_state['student_uploader_key']}"
            )
    else:
        c_sm1, c_sm2 = st.columns([2, 1])
        with c_sm1:
            st.markdown("**1️⃣ Nhập / sửa nhanh danh sách học viên**")
            default_student_rows = pd.DataFrame([
                {"Họ và tên": "NGUYỄN VĂN A", "Hạng_Khóa": "CE-16"},
                {"Họ và tên": "TRẦN VĂN B", "Hạng_Khóa": "CE-16"},
            ])
            edited_students = st.data_editor(
                default_student_rows,
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "Họ và tên": st.column_config.TextColumn("Họ và tên"),
                    "Hạng_Khóa": st.column_config.TextColumn("Hạng / Khóa", help="Ví dụ: CE-16, B01-K19, C1...")
                },
                key=f"student_editor_{st.session_state['student_uploader_key']}"
            )
            if edited_students is not None and not edited_students.empty:
                df_students = edited_students.copy()
                df_students["Họ và tên"] = df_students["Họ và tên"].fillna("").astype(str).str.strip().str.upper()
                df_students = df_students[df_students["Họ và tên"] != ""].reset_index(drop=True)
                df_students["Hạng_Khóa"] = df_students["Hạng_Khóa"].fillna("CE-16").astype(str).apply(
                    lambda v: clean_course_label(v, "CE-16")
                )
        with c_sm2:
            st.markdown("**2️⃣ Tải ảnh học viên**")
            student_uploads = st.file_uploader(
                "Tải ảnh học viên (JPG, PNG, WEBP hoặc ZIP)",
                type=["jpg", "jpeg", "png", "webp", "zip"],
                accept_multiple_files=True,
                key=f"student_imgs_manual_{st.session_state['student_uploader_key']}"
            )

    s_exact, s_no_accent = parse_uploaded_images(student_uploads)
    if student_uploads:
        st.info(f"📸 Đã nạp **{len(s_exact)}** ảnh học viên.")

    if not df_students.empty:
        st.divider()
        student_cards = []
        matched_count = 0

        matched_student_names = []
        for _, row in df_students.iterrows():
            _name = row["Họ và tên"]
            _norm = normalize_name(_name)
            if s_exact.get(_norm) or s_no_accent.get(remove_accents(_norm)):
                matched_student_names.append(_name)
        show_compact_horizontal_adjustment(
            matched_student_names, "student_offset_person", "student_offset"
        )

        for _, row in df_students.iterrows():
            st_name = row["Họ và tên"]
            st_course = row["Hạng_Khóa"]
            norm_st = normalize_name(st_name)
            matched_entry = s_exact.get(norm_st) or s_no_accent.get(remove_accents(norm_st))

            if matched_entry:
                matched_count += 1
                raw_filename, raw_bytes = matched_entry
                safe_person_key = re.sub(r"[^A-Z0-9]+", "_", normalize_name(st_name))[:60]
                photo_offset_x = int(st.session_state.get(f"student_offset_{safe_person_key}", 0))
                cropped_bytes, mode_label = cached_crop_image(
                    raw_bytes,
                    s_layout["target_w_px"],
                    s_layout["target_h_px"],
                    auto_trim,
                    face_center,
                    smart_straight_only,
                    trim_border,
                    face_scale,
                    photo_offset_x,
                    extra_trim_border,
                    face_offset_y,
                    auto_balance,
                    sharpen_img,
                    brightness_val,
                    contrast_val,
                )
                student_cards.append({
                    "name": st_name,
                    "course": st_course,
                    "file": raw_filename,
                    "image_bytes": cropped_bytes,
                    "mode": mode_label,
                    "status": "✅ Đã ghép"
                })
            elif not student_only_matched:
                student_cards.append({
                    "name": st_name,
                    "course": st_course,
                    "file": "—",
                    "image_bytes": None,
                    "mode": "—",
                    "status": "⚠️ Thiếu ảnh"
                })

        m1, m2, m3 = st.columns(3)
        m1.metric("Tổng học viên", len(df_students))
        m2.metric("Đã ghép ảnh", matched_count)
        m3.metric("Thiếu ảnh", len(df_students) - matched_count)

        st.dataframe(
            pd.DataFrame([
                {
                    "STT": idx + 1,
                    "Họ và tên": c["name"],
                    "Hạng/Khóa": clean_course_label(student_course_override, "CE-16") if student_course_override.strip() else clean_course_label(c["course"], "CE-16"),
                    "File ảnh": c["file"],
                    "Xử lý ảnh": c["mode"],
                    "Trạng thái": c["status"]
                }
                for idx, c in enumerate(student_cards)
            ]),
            use_container_width=True,
            height=220
        )

        preview_s = [c for c in student_cards if c.get("image_bytes")][:6]
        if preview_s:
            cols = st.columns(len(preview_s))
            for col, item in zip(cols, preview_s):
                with col:
                    st.image(item["image_bytes"], caption=f"{item['name']} ({item['mode']})", use_container_width=True)

        if student_cards:
            out_name = f"THE_HOC_VIEN_{(student_course_override or selected_sheet or 'DS').replace(' ', '_')}.docx"
            if st.button("🛠️ TẠO FILE WORD THẺ HỌC VIÊN (.DOCX)", type="primary", use_container_width=True, key="btn_student_docx"):
                with st.spinner("Đang dựng file Word học viên..."):
                    st.session_state["student_docx_bytes"] = build_cards_docx(
                        student_cards,
                        course_override=student_course_override,
                        role_title="HỌC VIÊN TẬP LÁI XE",
                        rank_prefix="TẬP LÁI XE HẠNG:",
                        default_course="CE-16",
                        layout_mode="student"
                    )
                    st.session_state["student_docx_name"] = out_name

            if st.session_state.get("student_docx_bytes"):
                st.download_button(
                    label="📥 TẢI FILE WORD THẺ HỌC VIÊN (.DOCX)",
                    data=st.session_state["student_docx_bytes"],
                    file_name=st.session_state.get("student_docx_name", out_name),
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                    key="dl_student_docx"
                )

# ------------------------------------------
# TAB 2: THẺ GIÁO VIÊN (GIỮ NGUYÊN CỠ LỚN)
# ------------------------------------------
with tab_giao_vien:
    c_t1, c_t2 = st.columns([4, 1])
    with c_t1:
        st.subheader("In phù hiệu / thẻ giáo viên dạy lái xe")
        st.caption("Khung & lề chuẩn • Chỉnh hạng dạy riêng cho từng giáo viên ngay trên bảng")
    with c_t2:
        st.button("🔄 Làm mới tab Giáo viên", on_click=reset_teacher_tab, use_container_width=True)

    col_g_cfg1, col_g_cfg2 = st.columns(2)
    with col_g_cfg1:
        teacher_rank_prefix = st.text_input(
            "Dòng hạng trên thẻ",
            value="DẠY LÁI XE HẠNG:",
            key="teacher_rank_prefix"
        )
    with col_g_cfg2:
        teacher_only_matched = st.checkbox("Chỉ xuất giáo viên đã có ảnh", value=False, key="teacher_only_matched")

    source_mode = st.radio(
        "Nguồn danh sách giáo viên:",
        ["File .docx mẫu phù hiệu giáo viên", "File Excel (.xlsx, .xls)", "Nhập / sửa tay nhanh"],
        horizontal=True,
        key="teacher_source_mode"
    )

    teacher_template_items = []
    df_teachers = pd.DataFrame()
    teacher_uploads = None

    if source_mode == "File .docx mẫu phù hiệu giáo viên":
        c_d1, c_d2 = st.columns(2)
        with c_d1:
            teacher_docx_file = st.file_uploader(
                "Tải file .docx phù hiệu giáo viên",
                type=["docx"],
                key=f"teacher_docx_{st.session_state['teacher_uploader_key']}"
            )
        with c_d2:
            teacher_uploads = st.file_uploader(
                "Tùy chọn: tải thêm ảnh/ZIP để thay thế hoặc bổ sung ảnh khớp tên",
                type=["jpg", "jpeg", "png", "webp", "zip"],
                accept_multiple_files=True,
                key=f"teacher_imgs_docx_{st.session_state['teacher_uploader_key']}"
            )
        if teacher_docx_file:
            teacher_template_items = parse_teacher_docx_template(teacher_docx_file.getvalue())
            st.success(f"Đã trích **{len(teacher_template_items)}** giáo viên từ file `.docx` mẫu.")

    elif source_mode == "File Excel (.xlsx, .xls)":
        c_e1, c_e2 = st.columns(2)
        with c_e1:
            teacher_excel = st.file_uploader(
                "Chọn file Excel danh sách giáo viên",
                type=["xlsx", "xls"],
                key=f"teacher_excel_{st.session_state['teacher_uploader_key']}"
            )
            if teacher_excel:
                t_bytes = teacher_excel.getvalue()
                t_xls = pd.ExcelFile(io.BytesIO(t_bytes))
                t_sheet = st.selectbox("Chọn Sheet giáo viên:", t_xls.sheet_names, key="teacher_sheet")
                df_teachers = load_person_excel(t_bytes, t_sheet, default_course="B2")
                st.success(f"Đã đọc **{len(df_teachers)}** giáo viên từ sheet `{t_sheet}`.")
        with c_e2:
            teacher_uploads = st.file_uploader(
                "Tải ảnh giáo viên (JPG, PNG, WEBP hoặc ZIP)",
                type=["jpg", "jpeg", "png", "webp", "zip"],
                accept_multiple_files=True,
                key=f"teacher_imgs_excel_{st.session_state['teacher_uploader_key']}"
            )

    else:
        c_m1, c_m2 = st.columns([2, 1])
        with c_m1:
            default_rows = pd.DataFrame([
                {"Họ và tên": "MAI DUY NHÂN", "Hạng_Khóa": "C1"},
                {"Họ và tên": "TRẦN ANH TÚ", "Hạng_Khóa": "D2"},
                {"Họ và tên": "PHAN TẤN VĂN", "Hạng_Khóa": "D"},
                {"Họ và tên": "NGUYỄN CHÁNH TRỰC", "Hạng_Khóa": "C1"},
            ])
            edited_teachers = st.data_editor(
                default_rows,
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "Họ và tên": st.column_config.TextColumn("Họ và tên"),
                    "Hạng_Khóa": st.column_config.SelectboxColumn(
                        "Hạng dạy",
                        options=RANK_OPTIONS,
                        required=True
                    )
                },
                key=f"teacher_editor_{st.session_state['teacher_uploader_key']}"
            )
            if edited_teachers is not None and not edited_teachers.empty:
                df_teachers = edited_teachers.copy()
                df_teachers["Họ và tên"] = df_teachers["Họ và tên"].fillna("").astype(str).str.strip().str.upper()
                df_teachers = df_teachers[df_teachers["Họ và tên"] != ""].reset_index(drop=True)
                df_teachers["Hạng_Khóa"] = df_teachers["Hạng_Khóa"].fillna("B2").astype(str).apply(
                    lambda v: clean_course_label(v, "B2")
                )
        with c_m2:
            teacher_uploads = st.file_uploader(
                "Tải ảnh giáo viên (JPG, PNG, WEBP hoặc ZIP)",
                type=["jpg", "jpeg", "png", "webp", "zip"],
                accept_multiple_files=True,
                key=f"teacher_imgs_manual_{st.session_state['teacher_uploader_key']}"
            )

    g_exact, g_no_accent = parse_uploaded_images(teacher_uploads)
    if teacher_uploads:
        st.info(f"📸 Đã nạp **{len(g_exact)}** ảnh giáo viên bổ sung.")

    teacher_cards = []
    matched_g = 0

    if teacher_template_items:
        available_template_names = []
        for _item in teacher_template_items:
            _n = _item["name"]
            _norm = normalize_name(_n)
            _override = g_exact.get(_norm) or g_no_accent.get(remove_accents(_norm))
            if (_override and _override[1]) or _item.get("image_bytes"):
                available_template_names.append(_n)
        show_compact_horizontal_adjustment(
            available_template_names, "teacher_template_offset_person", "teacher_template_offset"
        )
        for item in teacher_template_items:
            g_name = item["name"]
            g_course = item["course"]
            norm_g = normalize_name(g_name)
            override_img = g_exact.get(norm_g) or g_no_accent.get(remove_accents(norm_g))

            raw_bytes = override_img[1] if override_img else item.get("image_bytes")
            raw_file = override_img[0] if override_img else item.get("file", "—")

            if raw_bytes:
                matched_g += 1
                safe_person_key = re.sub(r"[^A-Z0-9]+", "_", normalize_name(g_name))[:60]
                photo_offset_x = int(st.session_state.get(f"teacher_template_offset_{safe_person_key}", 0))
                cropped_bytes, mode_label = cached_crop_image(
                    raw_bytes,
                    t_layout["target_w_px"],
                    t_layout["target_h_px"],
                    auto_trim,
                    face_center,
                    smart_straight_only,
                    trim_border,
                    face_scale,
                    photo_offset_x,
                    extra_trim_border,
                    face_offset_y,
                    auto_balance,
                    sharpen_img,
                    brightness_val,
                    contrast_val,
                )
                teacher_cards.append({
                    "name": g_name,
                    "course": g_course,
                    "file": raw_file,
                    "image_bytes": cropped_bytes,
                    "mode": mode_label,
                    "status": "✅ Đã ghép"
                })
            elif not teacher_only_matched:
                teacher_cards.append({
                    "name": g_name,
                    "course": g_course,
                    "file": "—",
                    "image_bytes": None,
                    "mode": "—",
                    "status": "⚠️ Thiếu ảnh"
                })

    elif not df_teachers.empty:
        available_manual_names = []
        for _, _row in df_teachers.iterrows():
            _n = _row["Họ và tên"]
            _norm = normalize_name(_n)
            if g_exact.get(_norm) or g_no_accent.get(remove_accents(_norm)):
                available_manual_names.append(_n)
        show_compact_horizontal_adjustment(
            available_manual_names, "teacher_manual_offset_person", "teacher_manual_offset"
        )
        for _, row in df_teachers.iterrows():
            g_name = row["Họ và tên"]
            g_course = row["Hạng_Khóa"]
            norm_g = normalize_name(g_name)
            matched_entry = g_exact.get(norm_g) or g_no_accent.get(remove_accents(norm_g))

            if matched_entry:
                matched_g += 1
                raw_filename, raw_bytes = matched_entry
                safe_person_key = re.sub(r"[^A-Z0-9]+", "_", normalize_name(g_name))[:60]
                photo_offset_x = int(st.session_state.get(f"teacher_manual_offset_{safe_person_key}", 0))
                cropped_bytes, mode_label = cached_crop_image(
                    raw_bytes,
                    t_layout["target_w_px"],
                    t_layout["target_h_px"],
                    auto_trim,
                    face_center,
                    smart_straight_only,
                    trim_border,
                    face_scale,
                    photo_offset_x,
                    extra_trim_border,
                    face_offset_y,
                    auto_balance,
                    sharpen_img,
                    brightness_val,
                    contrast_val,
                )
                teacher_cards.append({
                    "name": g_name,
                    "course": g_course,
                    "file": raw_filename,
                    "image_bytes": cropped_bytes,
                    "mode": mode_label,
                    "status": "✅ Đã ghép"
                })
            elif not teacher_only_matched:
                teacher_cards.append({
                    "name": g_name,
                    "course": g_course,
                    "file": "—",
                    "image_bytes": None,
                    "mode": "—",
                    "status": "⚠️ Thiếu ảnh"
                })

    if teacher_cards:
        st.divider()
        tg1, tg2, tg3 = st.columns(3)
        tg1.metric("Tổng giáo viên", len(teacher_cards))
        tg2.metric("Đã ghép ảnh", matched_g)
        tg3.metric("Thiếu ảnh", len(teacher_cards) - matched_g)

        st.caption("💡 Bấm trực tiếp vào ô **Hạng dạy** của từng giáo viên để chọn đúng hạng trước khi xuất file Word:")

        rank_df = pd.DataFrame([
            {
                "STT": idx + 1,
                "Họ và tên": c["name"],
                "Hạng dạy": clean_course_label(c["course"], "B2"),
                "Nguồn ảnh": c["file"],
                "Xử lý ảnh": c["mode"],
                "Trạng thái": c["status"]
            }
            for idx, c in enumerate(teacher_cards)
        ])

        edited_rank_df = st.data_editor(
            rank_df,
            use_container_width=True,
            hide_index=True,
            disabled=["STT", "Họ và tên", "Nguồn ảnh", "Xử lý ảnh", "Trạng thái"],
            column_config={
                "Hạng dạy": st.column_config.SelectboxColumn(
                    "Hạng dạy",
                    options=RANK_OPTIONS,
                    required=True
                )
            },
            key=f"teacher_rank_table_{st.session_state['teacher_uploader_key']}"
        )

        for idx in range(len(teacher_cards)):
            teacher_cards[idx]["course"] = clean_course_label(
                edited_rank_df.iloc[idx]["Hạng dạy"], "B2"
            )

        preview_g = [c for c in teacher_cards if c.get("image_bytes")][:6]
        if preview_g:
            cols = st.columns(len(preview_g))
            for col, item in zip(cols, preview_g):
                with col:
                    st.image(
                        item["image_bytes"],
                        caption=f"{item['name']} • Hạng {item['course']}",
                        use_container_width=True
                    )

        g_out_name = "PHU_HIEU_GIAO_VIEN_TONG_HOP.docx"
        if st.button("🛠️ TẠO FILE WORD PHÙ HIỆU GIÁO VIÊN (.DOCX)", type="primary", use_container_width=True, key="btn_teacher_docx"):
            with st.spinner("Đang dựng file Word phù hiệu giáo viên..."):
                st.session_state["teacher_docx_bytes"] = build_cards_docx(
                    teacher_cards,
                    course_override="",
                    role_title="GIÁO VIÊN DẠY LÁI XE",
                    rank_prefix=teacher_rank_prefix.strip() or "DẠY LÁI XE HẠNG:",
                    default_course="B2",
                    layout_mode="teacher"
                )
                st.session_state["teacher_docx_name"] = g_out_name

        if st.session_state.get("teacher_docx_bytes"):
            st.download_button(
                label="📥 TẢI FILE WORD PHÙ HIỆU GIÁO VIÊN (.DOCX)",
                data=st.session_state["teacher_docx_bytes"],
                file_name=st.session_state.get("teacher_docx_name", g_out_name),
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
                key="dl_teacher_docx"
            )

# ------------------------------------------
# TAB 3: IN THẺ NHỎ (DÀNH RIÊNG CHO TÚI NHỰA NHỎ)
# ------------------------------------------
with tab_the_nho:
    c_sm_h1, c_sm_h2 = st.columns([4, 1])
    with c_sm_h1:
        st.subheader("In thẻ nhỏ (Học viên & Giáo viên)")
        st.caption("Tùy chỉnh vừa túi nhựa nhỏ hơn — không ảnh hưởng 2 tab thẻ lớn cũ")
    with c_sm_h2:
        st.button("🔄 Làm mới tab Thẻ nhỏ", on_click=reset_small_tab, use_container_width=True)

    sz1, sz2 = st.columns(2)
    with sz1:
        small_w_cm = st.number_input("Rộng thẻ nhỏ (cm)", min_value=6.5, max_value=9.2, value=8.60, step=0.05, format="%.2f", key="small_w_cm")
    with sz2:
        small_h_cm = st.number_input("Cao thẻ nhỏ (cm)", min_value=4.5, max_value=6.2, value=5.40, step=0.05, format="%.2f", key="small_h_cm")
    small_only_matched = st.checkbox("Chỉ xuất người đã có ảnh", value=False, key="small_only_matched")

    small_params = get_small_layout_params(small_w_cm, small_h_cm)

    small_source_mode = st.radio(
        "Nguồn danh sách:",
        ["Nhập / sửa tay nhanh", "File Excel (.xlsx, .xls)", "File .docx mẫu phù hiệu giáo viên"],
        horizontal=True,
        key="small_source_mode"
    )

    small_base_items = []
    small_uploads = None

    if small_source_mode == "Nhập / sửa tay nhanh":
        cs1, cs2 = st.columns([2, 1])
        with cs1:
            default_small_df = pd.DataFrame([
                {"Họ và tên": "NGUYỄN VĂN A", "Đối tượng": "HỌC VIÊN", "Hạng_Khóa": "CE-16"},
                {"Họ và tên": "MAI DUY NHÂN", "Đối tượng": "GIÁO VIÊN", "Hạng_Khóa": "C1"},
            ])
            edited_small = st.data_editor(
                default_small_df,
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "Họ và tên": st.column_config.TextColumn("Họ và tên"),
                    "Đối tượng": st.column_config.SelectboxColumn("Đối tượng", options=ROLE_OPTIONS, required=True),
                    "Hạng_Khóa": st.column_config.TextColumn("Hạng / Khóa"),
                },
                key=f"small_editor_{st.session_state['small_uploader_key']}"
            )
            if edited_small is not None and not edited_small.empty:
                for _, r in edited_small.iterrows():
                    nm = str(r.get("Họ và tên") or "").strip().upper()
                    if not nm:
                        continue
                    rl = str(r.get("Đối tượng") or "HỌC VIÊN").strip().upper()
                    def_c = "B2" if rl == "GIÁO VIÊN" else "CE-16"
                    small_base_items.append({
                        "name": nm,
                        "role": rl,
                        "course": clean_course_label(r.get("Hạng_Khóa") or def_c, def_c),
                        "embedded_img": None,
                        "embedded_file": "—"
                    })
        with cs2:
            small_uploads = st.file_uploader(
                "Tải ảnh / ZIP",
                type=["jpg", "jpeg", "png", "webp", "zip"],
                accept_multiple_files=True,
                key=f"small_imgs_manual_{st.session_state['small_uploader_key']}"
            )

    elif small_source_mode == "File Excel (.xlsx, .xls)":
        ce1, ce2 = st.columns([2, 1])
        with ce1:
            small_excel = st.file_uploader(
                "Chọn file Excel (.xlsx, .xls)",
                type=["xlsx", "xls"],
                key=f"small_excel_{st.session_state['small_uploader_key']}"
            )
            small_excel_role = st.radio("Đối tượng trong file Excel:", ROLE_OPTIONS, horizontal=True, key="small_excel_role")
            if small_excel:
                sb = small_excel.getvalue()
                xls_s = pd.ExcelFile(io.BytesIO(sb))
                sheet_s = st.selectbox("Chọn Sheet:", xls_s.sheet_names, key="small_sheet")
                df_s = load_person_excel(sb, sheet_s, default_course="B2" if small_excel_role == "GIÁO VIÊN" else "CE-16")
                for _, r in df_s.iterrows():
                    small_base_items.append({
                        "name": r["Họ và tên"],
                        "role": small_excel_role,
                        "course": r["Hạng_Khóa"],
                        "embedded_img": None,
                        "embedded_file": "—"
                    })
                st.success(f"Đã đọc **{len(small_base_items)}** dòng từ sheet `{sheet_s}`.")
        with ce2:
            small_uploads = st.file_uploader(
                "Tải ảnh / ZIP",
                type=["jpg", "jpeg", "png", "webp", "zip"],
                accept_multiple_files=True,
                key=f"small_imgs_excel_{st.session_state['small_uploader_key']}"
            )

    else:
        cd1, cd2 = st.columns([2, 1])
        with cd1:
            small_docx = st.file_uploader(
                "Tải file .docx phù hiệu giáo viên",
                type=["docx"],
                key=f"small_docx_{st.session_state['small_uploader_key']}"
            )
            if small_docx:
                for item in parse_teacher_docx_template(small_docx.getvalue()):
                    small_base_items.append({
                        "name": item["name"],
                        "role": "GIÁO VIÊN",
                        "course": item["course"],
                        "embedded_img": item.get("image_bytes"),
                        "embedded_file": item.get("file", "(Từ file .docx mẫu)")
                    })
                st.success(f"Đã trích **{len(small_base_items)}** giáo viên từ file `.docx` mẫu.")
        with cd2:
            small_uploads = st.file_uploader(
                "Tùy chọn: tải thêm ảnh/ZIP để thay thế",
                type=["jpg", "jpeg", "png", "webp", "zip"],
                accept_multiple_files=True,
                key=f"small_imgs_docx_{st.session_state['small_uploader_key']}"
            )

    sm_exact, sm_no_accent = parse_uploaded_images(small_uploads)
    if small_uploads:
        st.info(f"📸 Đã nạp **{len(sm_exact)}** ảnh.")

    if small_base_items:
        st.divider()
        small_cards = []
        matched_sm = 0
        for item in small_base_items:
            nm = item["name"]
            norm_nm = normalize_name(nm)
            matched_entry = sm_exact.get(norm_nm) or sm_no_accent.get(remove_accents(norm_nm))
            raw_bytes = matched_entry[1] if matched_entry else item.get("embedded_img")
            raw_file = matched_entry[0] if matched_entry else item.get("embedded_file", "—")

            rl = item["role"]
            role_title = "GIÁO VIÊN DẠY LÁI XE" if rl == "GIÁO VIÊN" else "HỌC VIÊN TẬP LÁI XE"
            rank_prefix = "DẠY LÁI XE HẠNG:" if rl == "GIÁO VIÊN" else "TẬP LÁI XE HẠNG:"

            if raw_bytes:
                matched_sm += 1
                cropped_bytes, mode_label = cached_crop_image(
                    raw_bytes,
                    small_params["target_w_px"],
                    small_params["target_h_px"],
                    auto_trim,
                    face_center,
                    smart_straight_only,
                    trim_border,
                    face_scale,
                    0.0,
                    extra_trim_border,
                    face_offset_y,
                    auto_balance,
                    sharpen_img,
                    brightness_val,
                    contrast_val,
                )
                small_cards.append({
                    "name": nm,
                    "role": rl,
                    "role_title": role_title,
                    "rank_prefix": rank_prefix,
                    "course": item["course"],
                    "file": raw_file,
                    "image_bytes": cropped_bytes,
                    "mode": mode_label,
                    "status": "✅ Đã ghép"
                })
            elif not small_only_matched:
                small_cards.append({
                    "name": nm,
                    "role": rl,
                    "role_title": role_title,
                    "rank_prefix": rank_prefix,
                    "course": item["course"],
                    "file": "—",
                    "image_bytes": None,
                    "mode": "—",
                    "status": "⚠️ Thiếu ảnh"
                })

        sm1, sm2, sm3 = st.columns(3)
        sm1.metric("Tổng danh sách", len(small_base_items))
        sm2.metric("Đã ghép ảnh", matched_sm)
        sm3.metric("Thiếu ảnh", len(small_base_items) - matched_sm)

        preview_sm = [c for c in small_cards if c.get("image_bytes")][:6]
        if preview_sm:
            cols = st.columns(len(preview_sm))
            for col, item in zip(cols, preview_sm):
                with col:
                    st.image(item["image_bytes"], caption=f"{item['name']} ({item['course']})", use_container_width=True)

        if small_cards:
            sm_out_name = f"THE_NHO_{small_w_cm:.1f}x{small_h_cm:.1f}cm.docx"
            if st.button("🛠️ TẠO FILE WORD THẺ NHỎ (.DOCX)", type="primary", use_container_width=True, key="btn_small_docx"):
                with st.spinner("Đang dựng file Word thẻ nhỏ..."):
                    st.session_state["small_docx_bytes"] = build_cards_docx(
                        small_cards,
                        course_override="",
                        layout_mode="student",
                        custom_params=small_params
                    )
                    st.session_state["small_docx_name"] = sm_out_name
                st.success("✅ Đã tạo xong file Word thẻ nhỏ! Bấm nút tải xuống bên dưới.")

            if st.session_state.get("small_docx_bytes"):
                st.download_button(
                    label="📥 TẢI FILE WORD THẺ NHỎ (.DOCX)",
                    data=st.session_state["small_docx_bytes"],
                    file_name=st.session_state.get("small_docx_name", sm_out_name),
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                    key="dl_small_docx"
                )

# ------------------------------------------------------------------
# TAB 4 (MỚI): CÔNG CỤ ẢNH BỔ SUNG - ĐỘC LẬP VỚI 3 TAB CŨ
# Không thay đổi pipeline, dữ liệu hoặc cách xuất thẻ của các tab cũ.
# ------------------------------------------------------------------
def collect_extra_images(uploaded_files):
    """Đọc ảnh lẻ/ZIP vào bộ nhớ, không giải nén ra ổ đĩa."""
    items, errors = [], []
    allowed = (".jpg", ".jpeg", ".png", ".webp")
    for uf in uploaded_files or []:
        raw = uf.getvalue()
        if uf.name.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                    for info in zf.infolist():
                        inner = info.filename.replace("\\", "/")
                        base = os.path.basename(inner)
                        if info.is_dir() or not inner.lower().endswith(allowed) or base.startswith("."):
                            continue
                        try:
                            data = zf.read(info)
                            with Image.open(io.BytesIO(data)) as im:
                                im.verify()
                            items.append({"name": inner, "bytes": data})
                        except Exception as exc:
                            errors.append(f"{inner}: {exc}")
            except Exception as exc:
                errors.append(f"{uf.name}: ZIP không đọc được ({exc})")
        elif uf.name.lower().endswith(allowed):
            try:
                with Image.open(io.BytesIO(raw)) as im:
                    im.verify()
                items.append({"name": uf.name, "bytes": raw})
            except Exception as exc:
                errors.append(f"{uf.name}: ảnh không hợp lệ ({exc})")
    return items, errors


with tab_cong_cu_anh:
    st.subheader("Công cụ xử lý ảnh độc lập")
    st.caption("Tính năng mới: duyệt từng ảnh, tinh chỉnh riêng từng người và xuất toàn bộ ảnh JPG thành ZIP. Không tác động 3 tab tạo thẻ cũ.")

    extra_uploads = st.file_uploader(
        "Tải nhiều ảnh hoặc một/nhiều file ZIP",
        type=["jpg", "jpeg", "png", "webp", "zip"],
        accept_multiple_files=True,
        key="extra_image_tool_upload_v1"
    )
    extra_images, extra_errors = collect_extra_images(extra_uploads)

    if extra_errors:
        with st.expander(f"⚠️ Có {len(extra_errors)} tệp không đọc được"):
            for err in extra_errors:
                st.write(f"- {err}")

    if extra_images:
        st.success(f"Đã nạp {len(extra_images)} ảnh hợp lệ.")
        labels = [f"{i + 1:03d} · {item['name']}" for i, item in enumerate(extra_images)]
        selected_label = st.selectbox("Chọn ảnh để xem trước và chỉnh riêng", labels, key="extra_image_selected_v1")
        selected_idx = labels.index(selected_label)
        selected_item = extra_images[selected_idx]
        person_key = f"extra_img_{selected_idx}"

        with st.expander("⚙️ Cấu hình xử lý chung cho công cụ mới", expanded=True):
            ec1, ec2, ec3 = st.columns(3)
            with ec1:
                extra_auto_trim = st.checkbox("Nắn nghiêng theo 2 mắt", value=False, key="extra_auto_trim_v1")
                extra_smart = st.checkbox("Chỉ nắn khi nghiêng rõ", value=True, key="extra_smart_v1")
            with ec2:
                extra_trim = st.checkbox("Tự cắt viền / khung scan", value=True, key="extra_trim_v1")
                extra_face_center = st.checkbox("Tự căn khuôn mặt", value=True, key="extra_face_center_v1")
            with ec3:
                extra_balance = st.checkbox("Cân bằng sáng nhẹ", value=False, key="extra_balance_v1")
                extra_sharpen = st.checkbox("Tăng nét nhẹ", value=False, key="extra_sharpen_v1")
            extra_zoom = st.slider("Độ zoom khuôn mặt", 1.60, 3.40, 2.45, 0.05, key="extra_zoom_v1")
            extra_trim_edge = st.checkbox("Gọt thêm viền đen / bóng mép", value=False, key="extra_trim_edge_v1")

        st.markdown("**Tinh chỉnh riêng ảnh đang chọn**")
        ec4, ec5, ec6, ec7 = st.columns(4)
        with ec4:
            extra_x = st.slider("Căn ngang trái / phải (%)", -15, 15, 0, 1, key=f"{person_key}_x")
        with ec5:
            extra_y = st.slider("Căn dọc lên / xuống (%)", -10, 10, 0, 1, key=f"{person_key}_y")
        with ec6:
            extra_brightness = st.slider("Độ sáng", -40, 40, 0, 2, key=f"{person_key}_brightness")
        with ec7:
            extra_contrast = st.slider("Độ tương phản", 0.70, 1.40, 1.00, 0.05, key=f"{person_key}_contrast")

        try:
            preview_bytes, preview_mode = cached_crop_image(
                selected_item["bytes"], 584, 876,
                extra_auto_trim, extra_face_center, extra_smart,
                extra_trim, extra_zoom, extra_x, extra_trim_edge,
                extra_y, extra_balance, extra_sharpen,
                extra_brightness, extra_contrast
            )
            pv1, pv2 = st.columns(2)
            with pv1:
                st.markdown("**Ảnh gốc**")
                st.image(selected_item["bytes"], use_container_width=True)
            with pv2:
                st.markdown("**Ảnh sau xử lý**")
                st.image(preview_bytes, use_container_width=True)
                st.caption(f"Chế độ: {preview_mode}")
        except Exception as exc:
            preview_bytes = None
            st.error(f"Không thể xử lý ảnh đang chọn: {exc}")

        # Tự vô hiệu hóa gói ZIP cũ khi ảnh đầu vào hoặc thông số xử lý thay đổi.
        extra_export_signature = (
            tuple((item["name"], hash(item["bytes"])) for item in extra_images),
            extra_auto_trim, extra_smart, extra_trim, extra_face_center,
            extra_balance, extra_sharpen, extra_zoom, extra_trim_edge,
            tuple((idx, st.session_state.get(f"extra_img_{idx}_x", 0),
                   st.session_state.get(f"extra_img_{idx}_y", 0),
                   st.session_state.get(f"extra_img_{idx}_brightness", 0),
                   st.session_state.get(f"extra_img_{idx}_contrast", 1.0))
                  for idx in range(len(extra_images)))
        )
        if st.session_state.get("_extra_export_signature_v1") != extra_export_signature:
            st.session_state.pop("extra_image_zip_bytes_v1", None)
            st.session_state.pop("extra_image_zip_count_v1", None)
            st.session_state["_extra_export_signature_v1"] = extra_export_signature

        st.divider()
        st.markdown("**Xuất toàn bộ ảnh đã xử lý**")
        st.caption("Ảnh đang chọn sẽ dùng thông số riêng vừa chỉnh. Các ảnh còn lại dùng thông số mặc định của công cụ mới.")
        if st.button("📦 XỬ LÝ VÀ ĐÓNG GÓI TẤT CẢ ẢNH JPG", type="primary", use_container_width=True, key="extra_export_zip_btn_v1"):
            zip_buffer = io.BytesIO()
            report_rows = []
            used_names = set()
            success_count = 0
            with st.spinner("Đang xử lý và đóng gói ảnh..."):
                with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                    for idx, item in enumerate(extra_images):
                        key = f"extra_img_{idx}"
                        x_val = int(st.session_state.get(f"{key}_x", 0))
                        y_val = int(st.session_state.get(f"{key}_y", 0))
                        b_val = int(st.session_state.get(f"{key}_brightness", 0))
                        c_val = float(st.session_state.get(f"{key}_contrast", 1.0))
                        try:
                            out_bytes, mode = cached_crop_image(
                                item["bytes"], 584, 876,
                                extra_auto_trim, extra_face_center, extra_smart,
                                extra_trim, extra_zoom, x_val, extra_trim_edge,
                                y_val, extra_balance, extra_sharpen, b_val, c_val
                            )
                            stem = os.path.splitext(os.path.basename(item["name"]))[0]
                            stem = re.sub(r"[^A-Za-z0-9_\-À-ỹ ]+", "_", stem).strip() or f"ANH_{idx + 1:03d}"
                            out_name = f"{stem}.jpg"
                            suffix = 2
                            while out_name.lower() in used_names:
                                out_name = f"{stem}_{suffix}.jpg"
                                suffix += 1
                            used_names.add(out_name.lower())
                            zout.writestr(out_name, out_bytes)
                            success_count += 1
                            report_rows.append({"Tệp gốc": item["name"], "Tệp xuất": out_name, "Trạng thái": "Thành công", "Xử lý": mode})
                        except Exception as exc:
                            report_rows.append({"Tệp gốc": item["name"], "Tệp xuất": "", "Trạng thái": f"Lỗi: {exc}", "Xử lý": ""})
                    report_csv = pd.DataFrame(report_rows).to_csv(index=False).encode("utf-8-sig")
                    zout.writestr("BAO_CAO_XU_LY.csv", report_csv)
            st.session_state["extra_image_zip_bytes_v1"] = zip_buffer.getvalue()
            st.session_state["extra_image_zip_count_v1"] = success_count
            st.success(f"Đã xử lý thành công {success_count}/{len(extra_images)} ảnh.")

        if st.session_state.get("extra_image_zip_bytes_v1"):
            st.download_button(
                "⬇️ TẢI ZIP ẢNH JPG ĐÃ XỬ LÝ",
                data=st.session_state["extra_image_zip_bytes_v1"],
                file_name="ANH_DA_XU_LY.zip",
                mime="application/zip",
                use_container_width=True,
                key="extra_image_zip_download_v1"
            )
    else:
        st.info("Tải ảnh hoặc file ZIP lên để sử dụng công cụ mới. Các tab Học viên, Giáo viên và Thẻ nhỏ vẫn hoạt động độc lập như trước.")



# ------------------------------------------------------------------
# TAB 5 (MỚI): ĐÁNH GIÁ - ĐỀ XUẤT - DUYỆT THỦ CÔNG TỪNG ẢNH
# Tab này chỉ đọc ảnh gốc để đánh giá. Không tự chỉnh sửa ảnh.
# Mọi thay đổi chỉ xảy ra sau khi người dùng chủ động bấm áp dụng.
# ------------------------------------------------------------------
def review_assess_image(image_bytes):
    """Đo chỉ số ảnh và đưa khuyến nghị tham khảo; tuyệt đối không sửa ảnh."""
    with Image.open(io.BytesIO(image_bytes)) as pil:
        rgb = pil.convert("RGB")
        arr = np.array(rgb)
    bgr = cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)
    gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
    h, w = gray.shape[:2]
    brightness = float(np.mean(gray))
    contrast = float(np.std(gray))
    sharpness = float(cv2.Laplacian(gray, cv2.CV_64F).var())
    border = np.concatenate([gray[0, :], gray[-1, :], gray[:, 0], gray[:, -1]])
    dark_border_pct = float(np.mean(border < 65) * 100.0)

    face_count = 0
    face_box = None
    eye_angle = None
    try:
        cascade = get_cached_face_cascade()
        if cascade is not None:
            small = gray if max(h, w) <= 1400 else cv2.resize(gray, (int(w*1400/max(h,w)), int(h*1400/max(h,w))))
            faces = cascade.detectMultiScale(small, scaleFactor=1.08, minNeighbors=4,
                                             minSize=(max(30, int(small.shape[1]*0.08)), max(30, int(small.shape[0]*0.08)))
            )
            face_count = len(faces)
            if face_count:
                fx, fy, fw, fh = max(faces, key=lambda f: f[2]*f[3])
                scale_x, scale_y = w / small.shape[1], h / small.shape[0]
                face_box = (int(fx*scale_x), int(fy*scale_y), int(fw*scale_x), int(fh*scale_y))
                eye_cascade = get_cached_eye_cascade()
                if eye_cascade is not None:
                    roi = small[fy:fy+int(fh*0.68), fx:fx+fw]
                    eyes = eye_cascade.detectMultiScale(roi, scaleFactor=1.1, minNeighbors=5)
                    if len(eyes) >= 2:
                        eyes = sorted(eyes, key=lambda e:e[2]*e[3], reverse=True)[:2]
                        e1,e2 = sorted(eyes, key=lambda e:e[0])
                        dx=(e2[0]+e2[2]/2)-(e1[0]+e1[2]/2)
                        dy=(e2[1]+e2[3]/2)-(e1[1]+e1[3]/2)
                        if dx > 1:
                            eye_angle=float(np.degrees(np.arctan2(dy,dx)))
    except Exception:
        pass

    face_top_gap_pct = None
    face_center_offset_pct = None
    if face_box is not None:
        fx0, fy0, fw0, fh0 = face_box
        face_top_gap_pct = float(fy0 / max(h, 1) * 100.0)
        face_center_offset_pct = float(((fx0 + fw0/2.0) - w/2.0) / max(w, 1) * 100.0)

    suggestions=[]
    if brightness < 85:
        suggestions.append("Ảnh có vẻ thiếu sáng: cân nhắc tăng sáng nhẹ, xem lại vùng da để tránh cháy sáng.")
    elif brightness > 205:
        suggestions.append("Ảnh có vẻ quá sáng: cân nhắc giảm sáng; kiểm tra vùng trán và nền trắng.")
    else:
        suggestions.append("Độ sáng trung bình đang trong vùng tham khảo; chưa cần chỉnh nếu nhìn thực tế đã ổn.")
    if contrast < 35:
        suggestions.append("Tương phản thấp: có thể tăng tương phản rất nhẹ nếu ảnh bị nhạt.")
    elif contrast > 85:
        suggestions.append("Tương phản khá cao: tránh tăng thêm vì có thể làm gắt vùng sáng/tối.")
    if sharpness < 35:
        suggestions.append("Độ nét đo được thấp: kiểm tra phóng to trước; không nên cố tăng nét mạnh.")
    else:
        suggestions.append("Độ nét đo được tương đối ổn theo chỉ số Laplacian.")
    if dark_border_pct > 8:
        suggestions.append("Có dấu hiệu viền tối ở mép ảnh: kiểm tra bằng mắt trước khi quyết định cắt viền.")
    if face_count == 0:
        suggestions.append("Chưa phát hiện khuôn mặt tự động: cần tự kiểm tra, không tự căn mặt.")
    elif face_count > 1:
        suggestions.append(f"Phát hiện {face_count} khuôn mặt: cần xác nhận đúng người trước khi căn/cắt.")
    else:
        suggestions.append("Phát hiện một khuôn mặt; vẫn cần kiểm tra vị trí đỉnh đầu và vai bằng mắt.")
        if face_top_gap_pct is not None:
            if face_top_gap_pct < 3:
                suggestions.append(f"Khuôn mặt bắt đầu cách mép trên khoảng {face_top_gap_pct:.1f}% chiều cao ảnh: kiểm tra nguy cơ sát/cụt đỉnh đầu.")
            elif face_top_gap_pct > 20:
                suggestions.append(f"Khoảng từ mép trên đến vùng mặt khoảng {face_top_gap_pct:.1f}% chiều cao ảnh: kiểm tra xem đầu có quá thấp/nhỏ không.")
            else:
                suggestions.append(f"Vị trí vùng mặt cách mép trên khoảng {face_top_gap_pct:.1f}% chiều cao ảnh.")
        if face_center_offset_pct is not None and abs(face_center_offset_pct) > 5:
            side = "phải" if face_center_offset_pct > 0 else "trái"
            suggestions.append(f"Tâm khuôn mặt lệch về {side} khoảng {abs(face_center_offset_pct):.1f}% chiều rộng ảnh; chỉ căn nếu nhìn thấy lệch thật.")
    if eye_angle is not None and abs(eye_angle) >= 1.5:
        suggestions.append(f"Hai mắt có chênh góc khoảng {eye_angle:+.1f}°: chỉ nắn nếu quan sát thấy ảnh thật sự nghiêng.")
    elif eye_angle is not None:
        suggestions.append("Đường mắt gần ngang theo nhận diện; không có lý do tự động để nắn nghiêng.")

    return {
        "width":w,"height":h,"brightness":brightness,"contrast":contrast,
        "sharpness":sharpness,"dark_border_pct":dark_border_pct,
        "face_count":face_count,"eye_angle":eye_angle,"face_box":face_box,
        "face_top_gap_pct":face_top_gap_pct,"face_center_offset_pct":face_center_offset_pct,
        "suggestions":suggestions
    }


def review_apply_manual(image_bytes, do_crop, crop_trim, crop_face, crop_eyes,
                        crop_smart, crop_zoom, crop_x, crop_y,
                        rotate_deg, brightness, contrast, sharpen):
    """Chỉ áp dụng đúng các thao tác người dùng đã chọn và bấm xác nhận."""
    if (not do_crop and abs(float(rotate_deg)) < 0.05 and brightness == 0
            and abs(float(contrast)-1.0) <= 0.001 and not sharpen):
        return image_bytes, "Giữ nguyên ảnh gốc – không có thao tác chỉnh sửa được chọn"
    with Image.open(io.BytesIO(image_bytes)) as src:
        pil=src.convert("RGB")
    mode=[]
    if do_crop:
        pil, crop_label = auto_straighten_and_crop(
            pil, target_w_px=584, target_h_px=876,
            auto_trim_scan=crop_trim,
            auto_straighten_eyes=crop_eyes,
            face_center=crop_face,
            face_scale=crop_zoom,
            smart_straight_only=crop_smart,
            face_offset_x=crop_x,
            extra_trim_border=False,
            face_offset_y=crop_y,
            auto_balance=False, sharpen=False, brightness=0, contrast=1.0
        )
        mode.append("Cắt/căn 4:6: "+(crop_label or "đã thực hiện"))
    arr=cv2.cvtColor(np.array(pil), cv2.COLOR_RGB2BGR)
    if abs(float(rotate_deg)) >= 0.05:
        arr=rotate_image_white_bg(arr, float(rotate_deg))
        mode.append(f"Xoay thủ công {rotate_deg:+.1f}°")
    if brightness != 0 or abs(float(contrast)-1.0)>0.001:
        arr=cv2.convertScaleAbs(arr, alpha=float(contrast), beta=int(brightness))
        mode.append(f"Sáng {brightness:+d}, tương phản {contrast:.2f}")
    if sharpen:
        blur=cv2.GaussianBlur(arr,(0,0),sigmaX=1.0)
        arr=cv2.addWeighted(arr,1.22,blur,-0.22,0)
        mode.append("Tăng nét nhẹ")
    out=Image.fromarray(cv2.cvtColor(arr,cv2.COLOR_BGR2RGB))
    buf=io.BytesIO(); out.save(buf,format="JPEG",quality=94)
    return buf.getvalue(), ("; ".join(mode) if mode else "Không có thay đổi")


with tab_danh_gia_anh:
    st.subheader("Đánh giá và duyệt từng ảnh – bạn quyết định mọi thay đổi")
    st.info("Chế độ an toàn: hệ thống chỉ đo/đánh giá và đưa khuyến nghị. Không tự sửa ảnh. Ảnh gốc luôn được giữ riêng; chỉ thay đổi khi bạn bấm ‘Áp dụng chỉnh sửa cho ảnh này’. ")
    review_uploads=st.file_uploader(
        "Tải ảnh hoặc ZIP cần đánh giá",
        type=["jpg","jpeg","png","webp","zip"],
        accept_multiple_files=True,
        key="review_uploads_v2"
    )
    review_items, review_read_errors=collect_extra_images(review_uploads)
    if review_read_errors:
        with st.expander(f"Tệp không đọc được ({len(review_read_errors)})"):
            for msg in review_read_errors: st.write("- "+msg)

    if review_items:
        st.session_state.setdefault("review_originals_v2", {})
        st.session_state.setdefault("review_edits_v2", {})
        st.session_state.setdefault("review_approved_v2", set())
        review_ids=[]
        for i,item in enumerate(review_items):
            rid=f"{i}_{abs(hash(item['bytes']))}"
            review_ids.append(rid)
            st.session_state["review_originals_v2"][rid]=item["bytes"]
        review_labels=[f"{i+1:03d} · {item['name']}" for i,item in enumerate(review_items)]
        selected_review=st.selectbox("Chọn từng ảnh để đánh giá",review_labels,key="review_selected_v2")
        review_idx=review_labels.index(selected_review)
        review_item=review_items[review_idx]
        review_id=review_ids[review_idx]
        original=st.session_state["review_originals_v2"][review_id]
        current=st.session_state["review_edits_v2"].get(review_id,original)
        try:
            assessment=review_assess_image(original)
            st.markdown("#### Kết quả đánh giá ảnh gốc")
            m1,m2,m3,m4=st.columns(4)
            m1.metric("Kích thước",f"{assessment['width']} × {assessment['height']}")
            m2.metric("Độ sáng",f"{assessment['brightness']:.0f}/255")
            m3.metric("Độ nét",f"{assessment['sharpness']:.0f}")
            m4.metric("Khuôn mặt",str(assessment['face_count']))
            m5,m6,m7=st.columns(3)
            m5.metric("Tương phản",f"{assessment['contrast']:.1f}")
            m6.metric("Viền tối",f"{assessment['dark_border_pct']:.1f}%")
            m7.metric("Khoảng đỉnh đầu", "Chưa rõ" if assessment["face_top_gap_pct"] is None else f"{assessment['face_top_gap_pct']:.1f}%")
            with st.expander("📋 Khuyến nghị – chỉ tham khảo, không tự áp dụng",expanded=True):
                for tip in assessment["suggestions"]: st.write("• "+tip)
                if assessment["eye_angle"] is not None:
                    st.caption(f"Góc đường mắt máy nhận diện: {assessment['eye_angle']:+.1f}° (cần kiểm tra bằng mắt).")

            left,right=st.columns(2)
            with left:
                st.markdown("**Ảnh gốc (không thay đổi)**")
                st.image(original,use_container_width=True)
            with right:
                st.markdown("**Bản hiện tại**")
                st.image(current,use_container_width=True)
                st.caption("Đang hiển thị ảnh gốc" if current==original else "Đang hiển thị bản chỉnh đã lưu")

            with st.expander("🛠️ Chọn thao tác cho RIÊNG ảnh này",expanded=True):
                do_crop=st.checkbox("Tôi muốn cắt/căn ảnh về khung 4:6",value=False,key=f"rv_crop_{review_id}")
                rc1,rc2,rc3=st.columns(3)
                with rc1:
                    crop_trim=st.checkbox("Tự cắt viền scan",value=False,key=f"rv_trim_{review_id}",disabled=not do_crop)
                    crop_face=st.checkbox("Tự căn khuôn mặt",value=False,key=f"rv_face_{review_id}",disabled=not do_crop)
                with rc2:
                    crop_eyes=st.checkbox("Nắn theo hai mắt",value=False,key=f"rv_eyes_{review_id}",disabled=not do_crop)
                    crop_smart=st.checkbox("Chỉ nắn khi nghiêng rõ",value=True,key=f"rv_smart_{review_id}",disabled=not do_crop)
                with rc3:
                    crop_zoom=st.slider("Zoom mặt",1.60,3.40,2.45,0.05,key=f"rv_zoom_{review_id}",disabled=not do_crop)
                    crop_x=st.slider("Căn ngang (%)",-15,15,0,1,key=f"rv_x_{review_id}",disabled=not do_crop)
                    crop_y=st.slider("Căn dọc (%)",-10,10,0,1,key=f"rv_y_{review_id}",disabled=not do_crop)
                st.caption("Nếu không chọn cắt/căn 4:6, ảnh giữ nguyên kích thước gốc; chỉ áp dụng các chỉnh sửa bên dưới.")
                r1,r2,r3=st.columns(3)
                with r1: rotate_deg=st.slider("Xoay thủ công (độ)",-10.0,10.0,0.0,0.5,key=f"rv_rot_{review_id}")
                with r2: manual_bright=st.slider("Độ sáng",-50,50,0,1,key=f"rv_bri_{review_id}")
                with r3: manual_contrast=st.slider("Tương phản",0.60,1.50,1.00,0.05,key=f"rv_con_{review_id}")
                manual_sharpen=st.checkbox("Tăng nét nhẹ (chỉ khi thật sự cần)",value=False,key=f"rv_sharp_{review_id}")
                if st.button("ÁP DỤNG CHỈNH SỬA CHO ẢNH NÀY",type="primary",use_container_width=True,key=f"rv_apply_{review_id}"):
                    try:
                        edited,edit_note=review_apply_manual(
                            original,do_crop,crop_trim,crop_face,crop_eyes,crop_smart,
                            crop_zoom,crop_x,crop_y,rotate_deg,manual_bright,
                            manual_contrast,manual_sharpen
                        )
                        st.session_state["review_edits_v2"][review_id]=edited
                        st.session_state[f"review_note_{review_id}"]=edit_note
                        st.success("Đã tạo bản chỉnh riêng. Ảnh gốc vẫn được giữ nguyên.")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Không thể áp dụng chỉnh sửa: {exc}")

            if current!=original:
                st.caption("Thao tác đã áp dụng: "+st.session_state.get(f"review_note_{review_id}","Bản chỉnh thủ công"))
            act1,act2=st.columns(2)
            with act1:
                if st.button("↩️ Khôi phục ảnh gốc này",use_container_width=True,key=f"rv_restore_{review_id}"):
                    st.session_state["review_edits_v2"].pop(review_id,None)
                    st.session_state["review_approved_v2"].discard(review_id)
                    st.session_state.pop(f"review_note_{review_id}",None)
                    st.rerun()
            with act2:
                approved_now=review_id in st.session_state["review_approved_v2"]
                if st.button("☑️ Duyệt ảnh này" if not approved_now else "✓ Đã duyệt – bỏ duyệt",use_container_width=True,key=f"rv_approve_{review_id}"):
                    if approved_now: st.session_state["review_approved_v2"].discard(review_id)
                    else: st.session_state["review_approved_v2"].add(review_id)
                    st.rerun()
            st.divider()
            approved_count=sum(1 for rid in review_ids if rid in st.session_state["review_approved_v2"])
            edited_count=sum(1 for rid in review_ids if rid in st.session_state["review_edits_v2"])
            review_export_signature=(
                tuple(sorted(rid for rid in review_ids if rid in st.session_state["review_approved_v2"])),
                tuple((rid, hash(st.session_state["review_edits_v2"].get(rid,b""))) for rid in review_ids)
            )
            if st.session_state.get("_review_export_signature_v2") != review_export_signature:
                st.session_state.pop("review_zip_v2",None)
                st.session_state["_review_export_signature_v2"] = review_export_signature
            q1,q2,q3=st.columns(3)
            q1.metric("Tổng ảnh",len(review_items)); q2.metric("Đã chỉnh",edited_count); q3.metric("Đã duyệt",approved_count)
            if st.button("📦 ĐÓNG GÓI CÁC ẢNH ĐÃ DUYỆT",type="primary",use_container_width=True,key="rv_export_zip_v2",disabled=approved_count==0):
                zbuf=io.BytesIO(); used=set(); rows=[]
                with zipfile.ZipFile(zbuf,"w",compression=zipfile.ZIP_DEFLATED) as zf:
                    for idx,item in enumerate(review_items):
                        rid=review_ids[idx]
                        if rid not in st.session_state["review_approved_v2"]: continue
                        data=st.session_state["review_edits_v2"].get(rid,st.session_state["review_originals_v2"][rid])
                        stem=os.path.splitext(os.path.basename(item["name"]))[0]
                        stem=re.sub(r"[^A-Za-z0-9_\-À-ỹ ]+","_",stem).strip() or f"ANH_{idx+1:03d}"
                        out_name=stem+".jpg"; n=2
                        while out_name.lower() in used: out_name=f"{stem}_{n}.jpg"; n+=1
                        used.add(out_name.lower()); zf.writestr(out_name,data)
                        rows.append({"Ảnh gốc":item["name"],"Ảnh xuất":out_name,"Trạng thái":"Đã duyệt","Bản xuất":"Đã chỉnh" if rid in st.session_state["review_edits_v2"] else "Giữ nguyên ảnh gốc"})
                    zf.writestr("BAO_CAO_DUYET_ANH.csv",pd.DataFrame(rows).to_csv(index=False).encode("utf-8-sig"))
                st.session_state["review_zip_v2"]=zbuf.getvalue()
                st.success(f"Đã đóng gói {approved_count} ảnh được duyệt.")
            if st.session_state.get("review_zip_v2"):
                st.download_button("⬇️ TẢI ZIP ẢNH ĐÃ DUYỆT",data=st.session_state["review_zip_v2"],file_name="ANH_DA_DUYET.zip",mime="application/zip",use_container_width=True,key="rv_download_zip_v2")
        except Exception as exc:
            st.error(f"Không thể đánh giá ảnh này: {exc}")
    else:
        st.info("Tải ảnh lên để bắt đầu. Mỗi ảnh sẽ được đánh giá riêng; không có thao tác chỉnh sửa tự động.")
