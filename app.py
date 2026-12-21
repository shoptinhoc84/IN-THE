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


def clean_course_label(raw_val: str, default_val: str = "CE-16") -> str:
    s = re.sub(r"\s+", " ", str(raw_val or "")).strip()
    if not s or s.lower() == "nan":
        return default_val
    s = re.sub(r"\.20\d{2}$", "", s)
    s = s.replace(".", "-").upper()
    s = re.sub(r"\s+(T2|T3|T4|T5|T6|T7|CN).*$", "", s, flags=re.IGNORECASE).strip()
    return s


# ==========================================
# 2. TỰ ĐỘNG CẮT VIỀN SCAN, NẮN THẲNG 2 LỚP (CẠNH/KHUNG + 2 MẮT) & CROP CHUẨN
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

def _normalize_skew_deg(angle_deg: float) -> float:
    a = float(angle_deg)
    while a > 45.0:
        a -= 90.0
    while a < -45.0:
        a += 90.0
    return a

def detect_inner_photo_rect(img: np.ndarray):
    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)

    edges = cv2.Canny(blur, 30, 100)
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (7, 7))
    closed = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, kernel, iterations=2)

    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    best_rect = None
    best_area = 0
    for c in contours:
        x, y, bw, bh = cv2.boundingRect(c)
        area = bw * bh
        ratio = area / float(max(w * h, 1))
        aspect = bw / float(max(bh, 1))
        if 0.25 < ratio < 0.94 and 0.48 < aspect < 1.05 and area > best_area:
            best_area = area
            best_rect = (c, (x, y, bw, bh))
    return best_rect

def detect_line_skew_deg(img: np.ndarray):
    """Dò góc nghiêng từ các cạnh thẳng dài (mép scan, khung ảnh, đường ngang/dọc)."""
    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (3, 3), 0)
    edges = cv2.Canny(blur, 45, 135)

    min_len = max(50, int(min(h, w) * 0.28))
    lines = cv2.HoughLinesP(
        edges,
        rho=1,
        theta=np.pi / 180.0,
        threshold=45,
        minLineLength=min_len,
        maxLineGap=12
    )
    if lines is None or len(lines) == 0:
        return None

    angles = []
    weights = []
    for line in lines:
        x1, y1, x2, y2 = line[0]
        dx = float(x2 - x1)
        dy = float(y2 - y1)
        length = float(np.hypot(dx, dy))
        if length < min_len:
            continue
        deg = float(np.degrees(np.arctan2(dy, dx)))
        if abs(deg) <= 25.0:
            skew = deg
        elif 65.0 <= deg <= 115.0:
            skew = deg - 90.0
        elif -115.0 <= deg <= -65.0:
            skew = deg + 90.0
        else:
            continue
        angles.append(skew)
        weights.append(length)

    if not angles:
        return None

    arr_a = np.array(angles, dtype=np.float32)
    arr_w = np.array(weights, dtype=np.float32)
    median_a = float(np.median(arr_a))
    mask = np.abs(arr_a - median_a) <= 6.0
    if not np.any(mask):
        return None
    weighted_skew = float(np.sum(arr_a[mask] * arr_w[mask]) / max(np.sum(arr_w[mask]), 1e-6))
    if 0.35 <= abs(weighted_skew) <= 25.0:
        return weighted_skew
    return None

def detect_eye_skew_deg(img: np.ndarray, face_cascade):
    """Dò góc nghiêng theo 2 mắt trong vùng mắt phía trên khuôn mặt."""
    if face_cascade is None:
        return None
    eye_cascade = get_cached_eye_cascade()
    if eye_cascade is None:
        return None

    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    faces = face_cascade.detectMultiScale(
        gray, scaleFactor=1.1, minNeighbors=5, minSize=(int(w * 0.14), int(h * 0.14))
    )
    if len(faces) == 0:
        return None

    fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])
    roi_y1 = fy + int(fh * 0.16)
    roi_y2 = fy + int(fh * 0.56)
    roi_x1 = fx + int(fw * 0.08)
    roi_x2 = fx + int(fw * 0.92)
    eye_roi = gray[max(0, roi_y1):min(h, roi_y2), max(0, roi_x1):min(w, roi_x2)]
    if eye_roi.size == 0:
        return None

    eyes = eye_cascade.detectMultiScale(
        eye_roi,
        scaleFactor=1.08,
        minNeighbors=4,
        minSize=(max(14, int(fw * 0.12)), max(10, int(fh * 0.08)))
    )
    if len(eyes) < 2:
        return None

    eyes_sorted = sorted(eyes, key=lambda e: e[2] * e[3], reverse=True)
    centers = []
    for (ex, ey, ew, eh) in eyes_sorted:
        cx = ex + ew / 2.0
        cy = ey + eh / 2.0
        if all(abs(cx - prev[0]) > fw * 0.18 for prev in centers):
            centers.append((cx, cy))
        if len(centers) == 2:
            break

    if len(centers) < 2:
        return None

    centers.sort(key=lambda c: c[0])
    (lx, ly), (rx, ry) = centers
    dx = rx - lx
    if dx < fw * 0.18:
        return None

    angle_deg = float(np.degrees(np.arctan2(ry - ly, dx)))
    if 0.6 <= abs(angle_deg) <= 22.0:
        return angle_deg
    return None

def trim_white_margins_strict(img: np.ndarray, border_thresh: int = 236, max_trim_ratio: float = 0.22) -> np.ndarray:
    """Cắt sát viền giấy trắng / vệt đen mép scan / chữ dính ở 4 cạnh."""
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

    edge_strip = max(4, int(min(h, w) * 0.03))
    if top < edge_strip and float(np.mean(gray[0:edge_strip, :])) < 95:
        top = edge_strip
    if (h - bottom) < edge_strip and float(np.mean(gray[h - edge_strip:h, :])) < 95:
        bottom = h - edge_strip
    if left < edge_strip and float(np.mean(gray[:, 0:edge_strip])) < 95:
        left = edge_strip
    if (w - right) < edge_strip and float(np.mean(gray[:, w - edge_strip:w])) < 95:
        right = w - edge_strip

    bottom_search_start = int(h * 0.82)
    for y in range(bottom_search_start, h):
        row_dark = float(np.mean(gray[y, :] < 120))
        if row_dark > 0.08:
            if y > int(h * 0.86) and float(np.mean(gray[max(0, y - 6):max(1, y - 2), :])) > 225:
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
    face_center=True,
    face_scale=2.38,
    smart_straight_only=False,
    enable_eye_straighten=True
):
    work_img = pil_img.convert("RGB")
    if max(work_img.size) > MAX_IMAGE_SIDE:
        work_img = work_img.copy()
        work_img.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE), Image.Resampling.LANCZOS)

    img = cv2.cvtColor(np.array(work_img), cv2.COLOR_RGB2BGR)
    h, w = img.shape[:2]
    mode_parts = []
    face_cascade = get_cached_face_cascade()
    threshold_deg = 1.2 if smart_straight_only else 0.35

    if auto_trim_scan:
        found = detect_inner_photo_rect(img)
        rect_skew = None
        if found is not None:
            c, (x, y, bw, bh) = found
            rect = cv2.minAreaRect(c)
            (_, _), (rw, rh), angle = rect
            skew = angle if rw < rh else angle + 90
            skew = _normalize_skew_deg(skew)
            if 0.35 <= abs(skew) <= 25.0:
                rect_skew = skew

        line_skew = detect_line_skew_deg(img)
        chosen_skew = rect_skew
        if chosen_skew is None and line_skew is not None:
            chosen_skew = line_skew
        elif chosen_skew is not None and line_skew is not None:
            if chosen_skew * line_skew > 0 and abs(chosen_skew - line_skew) < 5.0:
                chosen_skew = 0.6 * chosen_skew + 0.4 * line_skew

        if chosen_skew is not None and abs(chosen_skew) >= threshold_deg:
            img = rotate_image_white_bg(img, chosen_skew)
            mode_parts.append(f"nắn {chosen_skew:+.1f}°")

        found2 = detect_inner_photo_rect(img)
        if found2 is not None:
            _, (x, y, bw, bh) = found2
            pad_x = int(bw * 0.03)
            pad_y = int(bh * 0.03)
            x1 = max(0, x + pad_x)
            y1 = max(0, y + pad_y)
            x2 = min(w, x + bw - pad_x)
            y2 = min(h, y + bh - pad_y)
            if (x2 - x1) > 60 and (y2 - y1) > 60:
                img = img[y1:y2, x1:x2]
                mode_parts.append("cắt khung")

        img = trim_white_margins_strict(img)

    if enable_eye_straighten:
        eye_skew = detect_eye_skew_deg(img, face_cascade)
        eye_thresh = 1.4 if smart_straight_only else 0.7
        if eye_skew is not None and abs(eye_skew) >= eye_thresh:
            img = rotate_image_white_bg(img, eye_skew)
            mode_parts.append(f"mắt {eye_skew:+.1f}°")
            if auto_trim_scan:
                img = trim_white_margins_strict(img)

    ch, cw = img.shape[:2]
    target_ratio = target_w_px / float(target_h_px)
    cropped = None

    if face_center and face_cascade is not None:
        f_gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        faces = face_cascade.detectMultiScale(
            f_gray, scaleFactor=1.1, minNeighbors=5, minSize=(int(cw * 0.14), int(ch * 0.14))
        )
        if len(faces) > 0:
            fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])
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

    if cropped is None:
        if cw / float(ch) > target_ratio:
            crop_h = ch
            crop_w = int(crop_h * target_ratio)
            x1 = (cw - crop_w) // 2
            cropped = img[:, x1:x1 + crop_w]
        else:
            crop_w = cw
            crop_h = int(crop_w / target_ratio)
            y1 = (ch - crop_h) // 2
            cropped = img[y1:y1 + crop_h, :]

    resized = cv2.resize(cropped, (target_w_px, target_h_px), interpolation=cv2.INTER_LANCZOS4)
    label = ", ".join(mode_parts) if mode_parts else "giữ nguyên"
    return Image.fromarray(cv2.cvtColor(resized, cv2.COLOR_BGR2RGB)), label

@st.cache_data(show_spinner=False)
def cached_crop_image(
    img_bytes: bytes,
    target_w_px: int,
    target_h_px: int,
    auto_trim_scan: bool,
    face_center: bool,
    smart_straight_only: bool,
    trim_border: bool,
    face_scale: float
):
    pil = Image.open(io.BytesIO(img_bytes))
    out_pil, mode_label = auto_straighten_and_crop(
        pil,
        target_w_px=target_w_px,
        target_h_px=target_h_px,
        auto_trim_scan=(auto_trim_scan or trim_border),
        face_center=face_center,
        face_scale=face_scale,
        smart_straight_only=smart_straight_only,
        enable_eye_straighten=auto_trim_scan,
    )
    buf = io.BytesIO()
    out_pil.save(buf, format="JPEG", quality=92)
    return buf.getvalue(), mode_label
