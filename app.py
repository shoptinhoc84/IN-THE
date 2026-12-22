import io
import os
import re
import unicodedata
import zipfile
import tempfile
import subprocess
import hashlib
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
    st.session_state.pop("student_pdf_bytes", None)
    st.session_state.pop("student_pdf_name", None)
    st.session_state.pop("student_review_approved", None)
    st.rerun()


def reset_teacher_tab():
    st.session_state["teacher_uploader_key"] += 1
    st.session_state.pop("teacher_docx_bytes", None)
    st.session_state.pop("teacher_docx_name", None)
    st.session_state.pop("teacher_pdf_bytes", None)
    st.session_state.pop("teacher_pdf_name", None)
    st.session_state.pop("teacher_review_approved", None)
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
# 2. TỰ ĐỘNG CẮT VIỀN SCAN (CODE CŨ) & CROP CHUẨN KHUNG ẢNH THẺ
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
        if 0.25 < ratio < 0.92 and 0.50 < aspect < 0.95 and area > best_area:
            best_area = area
            best_rect = (c, (x, y, bw, bh))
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
    face_center=True,
    face_scale=2.38,
    smart_straight_only=False,
    face_offset_x=0.0
):
    work_img = pil_img.convert("RGB")
    if max(work_img.size) > MAX_IMAGE_SIDE:
        work_img = work_img.copy()
        work_img.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE), Image.Resampling.LANCZOS)

    img = cv2.cvtColor(np.array(work_img), cv2.COLOR_RGB2BGR)
    h, w = img.shape[:2]
    mode_parts = []

    if auto_trim_scan:
        found = detect_inner_photo_rect(img)
        if found is not None:
            c, (x, y, bw, bh) = found
            rect = cv2.minAreaRect(c)
            (_, _), (rw, rh), angle = rect
            skew = angle if rw < rh else angle + 90
            if skew > 45:
                skew -= 90
            elif skew < -45:
                skew += 90

            if (not smart_straight_only or abs(skew) >= 1.2) and 0.3 <= abs(skew) <= 25.0:
                img = rotate_image_white_bg(img, skew)
                mode_parts.append(f"nắn {skew:+.1f}°")
                found2 = detect_inner_photo_rect(img)
                if found2 is not None:
                    _, (x, y, bw, bh) = found2

            pad_x = int(bw * 0.04)
            pad_y = int(bh * 0.04)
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

    if face_center:
        face_cascade = get_cached_face_cascade()
        if face_cascade is not None:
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

                # Căn ngang được áp dụng sau khi resize để vẫn có tác dụng
                # cả khi khung crop đã chiếm hết chiều ngang ảnh gốc.
                x1 = int(np.clip(face_cx - crop_w / 2.0, 0, max(0, cw - crop_w)))
                y1 = int(np.clip(face_cy - crop_h * 0.42, 0, max(0, ch - crop_h)))
                cropped = img[y1:y1 + crop_h, x1:x1 + crop_w]
                mode_parts.append("căn mặt")

    if cropped is None:
        # Fallback khi không nhận diện được mặt: vẫn áp dụng zoom và căn ngang.
        if cw / float(ch) > target_ratio:
            base_h = ch
            base_w = int(base_h * target_ratio)
        else:
            base_w = cw
            base_h = int(base_w / target_ratio)

        zoom_factor = 2.45 / max(float(face_scale), 0.1)
        crop_w = max(1, min(cw, int(base_w / zoom_factor)))
        crop_h = max(1, min(ch, int(crop_w / target_ratio)))
        if crop_h > ch:
            crop_h = ch
            crop_w = max(1, min(cw, int(crop_h * target_ratio)))

        x1 = int(np.clip((cw - crop_w) / 2.0, 0, max(0, cw - crop_w)))
        y1 = int(np.clip((ch - crop_h) / 2.0, 0, max(0, ch - crop_h)))
        cropped = img[y1:y1 + crop_h, x1:x1 + crop_w]
        mode_parts.append("cắt giữa + zoom")

    resized = cv2.resize(cropped, (target_w_px, target_h_px), interpolation=cv2.INTER_LANCZOS4)

    # Dịch trực tiếp ảnh đầu ra: không phụ thuộc phần chiều ngang dư của ảnh gốc.
    # Số dương đưa khuôn mặt sang phải; số âm đưa sang trái.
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
    auto_trim_scan: bool,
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
        auto_trim_scan=(auto_trim_scan or trim_border),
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
    # Kích thước mới: mỗi thẻ rộng đúng 9.00 cm (90 mm).
    # Giữ nguyên chiều cao khung cũ và khe giữa hai thẻ.
    return dict(
        top_margin=1.0,
        bottom_margin=1.0,
        left_margin=1.0,
        right_margin=1.0,
        img_cell_w=3.000,
        txt_cell_w=6.000,
        gap_w=0.388,
        head_h=1.228,
        body_h=4.588,
        pic_w=3.000,
        pic_h=4.500,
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


def build_cards_docx(
    cards_data: list,
    course_override: str = "",
    role_title: str = "HỌC VIÊN TẬP LÁI XE",
    rank_prefix: str = "TẬP LÁI XE HẠNG:",
    default_course: str = "CE-16",
    layout_mode: str = "student"
) -> bytes:
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)

    p = get_layout_params(layout_mode)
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
            p_t1.paragraph_format.space_before = Pt(0)
            p_t1.paragraph_format.space_after = Pt(0)
            p_t1.paragraph_format.space_before = Pt(2.95)
            p_t1.paragraph_format.line_spacing = 1.0
            set_paragraph_keep_with_next(p_t1, keep_next=True, keep_together=True)
            rt1 = p_t1.add_run(role_title)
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

            hang_full = f"{rank_prefix} {hang_text}"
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


def convert_docx_to_pdf(docx_bytes: bytes) -> bytes:
    """Chuyển DOCX sang PDF bằng LibreOffice headless (cài qua packages.txt)."""
    office_bin = shutil.which("soffice") or shutil.which("libreoffice")
    if not office_bin:
        raise RuntimeError(
            "Không tìm thấy LibreOffice. Hãy cài libreoffice-writer trong packages.txt "
            "và khởi động lại dịch vụ."
        )

    with tempfile.TemporaryDirectory() as temp_dir:
        input_path = os.path.join(temp_dir, "cards.docx")
        output_path = os.path.join(temp_dir, "cards.pdf")
        with open(input_path, "wb") as f:
            f.write(docx_bytes)

        result = subprocess.run(
            [
                office_bin,
                "--headless",
                "--convert-to", "pdf",
                "--outdir", temp_dir,
                input_path,
            ],
            capture_output=True,
            text=True,
            timeout=180,
            check=False,
        )
        if result.returncode != 0 or not os.path.exists(output_path):
            details = (result.stderr or result.stdout or "Không rõ nguyên nhân").strip()
            raise RuntimeError(f"LibreOffice không chuyển được PDF: {details[:700]}")

        with open(output_path, "rb") as f:
            return f.read()


def review_item_key(card: dict) -> str:
    """Khóa duyệt theo đúng người + nội dung ảnh, không dùng số thứ tự dòng."""
    image = card.get("image_bytes") or b""
    image_hash = hashlib.sha256(image).hexdigest() if image else ""
    raw = "|".join([
        str(card.get("name", "")),
        str(card.get("course", "")),
        str(card.get("file", "")),
        image_hash,
    ])
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def review_widget_signature(cards: list) -> str:
    """Tạo chữ ký ổn định cho bảng duyệt; thay đổi khi danh sách/ảnh thay đổi."""
    payload = "|".join(review_item_key(card) for card in cards)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()[:16]


def invalidate_export_if_changed(kind: str, cards: list, extra: str = "") -> None:
    """Xóa file xuất cũ nếu danh sách thẻ đã duyệt hoặc tùy chọn thay đổi."""
    payload = "|".join(review_item_key(card) for card in cards) + "||" + str(extra)
    current_signature = hashlib.sha256(payload.encode("utf-8")).hexdigest()
    state_key = f"{kind}_export_signature"
    previous_signature = st.session_state.get(state_key)

    # Lần đầu chỉ ghi nhận chữ ký; các lần sau chỉ xóa file khi nội dung đổi.
    if previous_signature is not None and previous_signature != current_signature:
        for suffix in ("docx_bytes", "docx_name", "pdf_bytes", "pdf_name", "pdf_error"):
            st.session_state.pop(f"{kind}_{suffix}", None)
    st.session_state[state_key] = current_signature


def make_review_table(cards: list, key_prefix: str) -> pd.DataFrame:
    """Tạo bảng duyệt riêng; mặc định chưa duyệt để tránh xuất nhầm."""
    previous = st.session_state.get(f"{key_prefix}_approved", {})
    rows = []
    for idx, card in enumerate(cards):
        rows.append({
            "Duyệt": bool(previous.get(review_item_key(card), False)),
            "STT": idx + 1,
            "Họ và tên": card.get("name", ""),
            "Hạng/Khóa": card.get("course", ""),
            "Ảnh": "Có ảnh" if card.get("image_bytes") else "Thiếu ảnh",
            "Xử lý": card.get("mode", "—"),
        })
    return pd.DataFrame(rows)


def save_review_state(review_df: pd.DataFrame, key_prefix: str, cards: list):
    st.session_state[f"{key_prefix}_approved"] = {
        review_item_key(cards[i]): bool(review_df.iloc[i]["Duyệt"])
        for i in range(min(len(cards), len(review_df)))
    }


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
# 5. GIAO DIỆN STREAMLIT (2 TAB RIÊNG)
# ==========================================
st.title("🪪 TẠO THẺ HỌC VIÊN & GIÁO VIÊN TỰ ĐỘNG")
st.caption("Trung tâm GDNN và SHLX Nguyễn Trình • Tự cắt viền scan, căn mặt đều & khớp sát khung Word")

with st.sidebar:
    st.header("⚙️ Cấu hình xử lý ảnh")
    trim_border = st.checkbox("Tự cắt viền trắng / mép scan", value=True)
    smart_straight_only = st.checkbox(
        "Chỉ nắn khi mắt nghiêng rõ (bỏ qua ảnh đã ngay)",
        value=True
    )
    auto_trim = st.checkbox("Tự động nắn độ nghiêng theo 2 mắt (tắt = không xoay)", value=True)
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

    # Khi đổi cấu hình xử lý chung, xóa file Word cũ để tránh tải nhầm bản chưa cập nhật.
    crop_settings = (face_scale, face_center, auto_trim, trim_border, smart_straight_only)
    if st.session_state.get("_last_crop_settings") != crop_settings:
        st.session_state["_last_crop_settings"] = crop_settings
        st.session_state.pop("student_docx_bytes", None)
        st.session_state.pop("student_docx_name", None)
        st.session_state.pop("student_pdf_bytes", None)
        st.session_state.pop("student_pdf_name", None)
        st.session_state.pop("teacher_docx_bytes", None)
        st.session_state.pop("teacher_docx_name", None)
        st.session_state.pop("teacher_pdf_bytes", None)
        st.session_state.pop("teacher_pdf_name", None)

s_layout = get_layout_params("student")
t_layout = get_layout_params("teacher")

tab_hoc_vien, tab_giao_vien = st.tabs(["🎓 Thẻ Học Viên", "🪪 Thẻ Giáo Viên"])

# ------------------------------------------
# TAB 1: THẺ HỌC VIÊN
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
            "Tên Hạng / Khóa in trên thẻ học viên (Để trống = tự lấy từ Excel)",
            value="",
            placeholder="Ví dụ: CE-16 hoặc B01-K19",
            key="student_course_override"
        )
    with col_s_cfg2:
        student_only_matched = st.checkbox("Chỉ xuất học viên đã có ảnh", value=False, key="student_only_matched")

    student_source_mode = st.radio(
        "Nguồn danh sách học viên:",
        ["File Excel (.xlsx, .xls)", "Nhập thủ công 1–2 học viên"],
        horizontal=True,
        key="student_source_mode"
    )

    df_students = pd.DataFrame()
    selected_sheet = None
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
                for idx, sheet_name in enumerate(xls.sheet_names):
                    if sheet_name.lower() in ["danh_sach", "phan_cong_gv"]:
                        default_idx = idx
                        break
                selected_sheet = st.selectbox(
                    "Chọn Sheet danh sách:", xls.sheet_names,
                    index=default_idx, key="student_sheet"
                )
                df_students = load_person_excel(excel_bytes, selected_sheet, default_course="CE-16")
                st.success(f"Đã đọc được **{len(df_students)}** học viên từ sheet `{selected_sheet}`.")
        with col2:
            st.markdown("**2️⃣ Tải ảnh học viên**")
            student_uploads = st.file_uploader(
                "Chọn nhiều file ảnh (JPG, PNG, WEBP) hoặc 1 file ZIP",
                type=["jpg", "jpeg", "png", "webp", "zip"],
                accept_multiple_files=True,
                key=f"student_imgs_{st.session_state['student_uploader_key']}"
            )
    else:
        st.markdown("**Nhập thông tin trực tiếp (không cần file Excel)**")
        st.caption("Nhập tối đa 2 học viên. Có thể để trống dòng chưa sử dụng; tên ảnh nên trùng với họ tên để tự ghép ảnh.")
        default_student_rows = pd.DataFrame([
            {"Họ và tên": "", "Hạng_Khóa": "CE-16"},
            {"Họ và tên": "", "Hạng_Khóa": "CE-16"},
        ])
        edited_students = st.data_editor(
            default_student_rows,
            num_rows="fixed",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Họ và tên": st.column_config.TextColumn("Họ và tên", required=False),
                "Hạng_Khóa": st.column_config.TextColumn("Hạng / Khóa", required=False),
            },
            key=f"student_manual_editor_{st.session_state['student_uploader_key']}"
        )
        if edited_students is not None and not edited_students.empty:
            df_students = edited_students.copy()
            df_students["Họ và tên"] = df_students["Họ và tên"].fillna("").astype(str).str.strip().str.upper()
            df_students["Hạng_Khóa"] = df_students["Hạng_Khóa"].fillna("").astype(str).str.strip()
            df_students = df_students[df_students["Họ và tên"] != ""].reset_index(drop=True)
        selected_sheet = "NHAP_TAY"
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
            st.subheader("3️⃣ Duyệt ảnh và danh sách trước khi xuất")
            st.caption(
                "Đánh dấu cột Duyệt cho từng thẻ muốn xuất. Mặc định tất cả đều chưa duyệt; "
                "chỉ những dòng đã tích mới được đưa vào DOCX/PDF."
            )

            review_s = make_review_table(student_cards, "student_review")
            edited_review_s = st.data_editor(
                review_s,
                use_container_width=True,
                hide_index=True,
                disabled=["STT", "Họ và tên", "Hạng/Khóa", "Ảnh", "Xử lý"],
                column_config={
                    "Duyệt": st.column_config.CheckboxColumn(
                        "Duyệt",
                        help="Tích chọn thẻ đã kiểm tra và đồng ý xuất.",
                        default=False
                    )
                },
                key=f"student_review_table_{st.session_state['student_uploader_key']}_{review_widget_signature(student_cards)}"
            )
            save_review_state(edited_review_s, "student_review", student_cards)
            approved_student_cards = [
                student_cards[i]
                for i in range(min(len(student_cards), len(edited_review_s)))
                if bool(edited_review_s.iloc[i]["Duyệt"])
            ]
            invalidate_export_if_changed(
                "student",
                approved_student_cards,
                extra=f"{student_course_override}|{selected_sheet or ''}"
            )
            missing_approved = sum(1 for c in approved_student_cards if not c.get("image_bytes"))
            a1, a2, a3 = st.columns(3)
            a1.metric("Tổng thẻ", len(student_cards))
            a2.metric("Đã duyệt", len(approved_student_cards))
            a3.metric("Đã duyệt nhưng thiếu ảnh", missing_approved)

            if missing_approved:
                st.warning(
                    "Có thẻ đã duyệt nhưng chưa có ảnh. Những thẻ này sẽ được xuất với ô "
                    "“Chưa có ảnh”. Bỏ tích nếu không muốn xuất các thẻ đó."
                )

            out_base = f"THE_HOC_VIEN_{(student_course_override or selected_sheet or 'DS').replace(' ', '_')}"
            if st.button(
                "🛠️ TẠO DOCX + PDF THẺ HỌC VIÊN",
                type="primary",
                use_container_width=True,
                key="btn_student_docx"
            ):
                if not approved_student_cards:
                    st.warning("Bạn cần duyệt ít nhất một thẻ trước khi xuất.")
                else:
                    with st.spinner("Đang tạo DOCX và chuyển PDF..."):
                        student_docx = build_cards_docx(
                            approved_student_cards,
                            course_override=student_course_override,
                            role_title="HỌC VIÊN TẬP LÁI XE",
                            rank_prefix="TẬP LÁI XE HẠNG:",
                            default_course="CE-16",
                            layout_mode="student"
                        )
                        st.session_state["student_docx_bytes"] = student_docx
                        st.session_state["student_docx_name"] = f"{out_base}.docx"
                        try:
                            st.session_state["student_pdf_bytes"] = convert_docx_to_pdf(student_docx)
                            st.session_state["student_pdf_name"] = f"{out_base}.pdf"
                            st.session_state.pop("student_pdf_error", None)
                            st.success("Đã tạo thành công cả DOCX và PDF.")
                        except Exception as exc:
                            st.session_state.pop("student_pdf_bytes", None)
                            st.session_state.pop("student_pdf_name", None)
                            st.session_state["student_pdf_error"] = str(exc)
                            st.warning("Đã tạo DOCX; PDF chưa tạo được. Kiểm tra cấu hình LibreOffice.")

            if st.session_state.get("student_docx_bytes"):
                st.download_button(
                    label="📥 TẢI FILE WORD (.DOCX)",
                    data=st.session_state["student_docx_bytes"],
                    file_name=st.session_state.get("student_docx_name", f"{out_base}.docx"),
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                    key="dl_student_docx"
                )
            if st.session_state.get("student_pdf_bytes"):
                st.download_button(
                    label="📥 TẢI FILE PDF (.PDF)",
                    data=st.session_state["student_pdf_bytes"],
                    file_name=st.session_state.get("student_pdf_name", f"{out_base}.pdf"),
                    mime="application/pdf",
                    use_container_width=True,
                    key="dl_student_pdf"
                )
            if st.session_state.get("student_pdf_error"):
                st.error(st.session_state["student_pdf_error"])


# ------------------------------------------
# TAB 2: THẺ GIÁO VIÊN (KÍCH THƯỚC THEO APP 86)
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

        st.subheader("3️⃣ Duyệt ảnh và danh sách trước khi xuất")
        st.caption(
            "Đánh dấu cột Duyệt cho từng thẻ muốn xuất. Mặc định tất cả đều chưa duyệt; "
            "chỉ những dòng đã tích mới được đưa vào DOCX/PDF."
        )
        review_g = make_review_table(teacher_cards, "teacher_review")
        edited_review_g = st.data_editor(
            review_g,
            use_container_width=True,
            hide_index=True,
            disabled=["STT", "Họ và tên", "Hạng/Khóa", "Ảnh", "Xử lý"],
            column_config={
                "Duyệt": st.column_config.CheckboxColumn(
                    "Duyệt",
                    help="Tích chọn thẻ đã kiểm tra và đồng ý xuất.",
                    default=False
                )
            },
            key=f"teacher_review_table_{st.session_state['teacher_uploader_key']}_{review_widget_signature(teacher_cards)}"
        )
        save_review_state(edited_review_g, "teacher_review", teacher_cards)
        approved_teacher_cards = [
            teacher_cards[i]
            for i in range(min(len(teacher_cards), len(edited_review_g)))
            if bool(edited_review_g.iloc[i]["Duyệt"])
        ]
        invalidate_export_if_changed(
            "teacher",
            approved_teacher_cards,
            extra=teacher_rank_prefix.strip() or "DẠY LÁI XE HẠNG:"
        )
        missing_approved_g = sum(1 for c in approved_teacher_cards if not c.get("image_bytes"))
        a1, a2, a3 = st.columns(3)
        a1.metric("Tổng thẻ", len(teacher_cards))
        a2.metric("Đã duyệt", len(approved_teacher_cards))
        a3.metric("Đã duyệt nhưng thiếu ảnh", missing_approved_g)

        if missing_approved_g:
            st.warning(
                "Có thẻ đã duyệt nhưng chưa có ảnh. Những thẻ này sẽ được xuất với ô "
                "“Chưa có ảnh”. Bỏ tích nếu không muốn xuất các thẻ đó."
            )

        g_out_base = "PHU_HIEU_GIAO_VIEN_TONG_HOP"
        if st.button(
            "🛠️ TẠO DOCX + PDF PHÙ HIỆU GIÁO VIÊN",
            type="primary",
            use_container_width=True,
            key="btn_teacher_docx"
        ):
            if not approved_teacher_cards:
                st.warning("Bạn cần duyệt ít nhất một thẻ trước khi xuất.")
            else:
                with st.spinner("Đang tạo DOCX và chuyển PDF..."):
                    teacher_docx = build_cards_docx(
                        approved_teacher_cards,
                        course_override="",
                        role_title="GIÁO VIÊN DẠY LÁI XE",
                        rank_prefix=teacher_rank_prefix.strip() or "DẠY LÁI XE HẠNG:",
                        default_course="B2",
                        layout_mode="teacher"
                    )
                    st.session_state["teacher_docx_bytes"] = teacher_docx
                    st.session_state["teacher_docx_name"] = f"{g_out_base}.docx"
                    try:
                        st.session_state["teacher_pdf_bytes"] = convert_docx_to_pdf(teacher_docx)
                        st.session_state["teacher_pdf_name"] = f"{g_out_base}.pdf"
                        st.session_state.pop("teacher_pdf_error", None)
                        st.success("Đã tạo thành công cả DOCX và PDF.")
                    except Exception as exc:
                        st.session_state.pop("teacher_pdf_bytes", None)
                        st.session_state.pop("teacher_pdf_name", None)
                        st.session_state["teacher_pdf_error"] = str(exc)
                        st.warning("Đã tạo DOCX; PDF chưa tạo được. Kiểm tra cấu hình LibreOffice.")

        if st.session_state.get("teacher_docx_bytes"):
            st.download_button(
                label="📥 TẢI FILE WORD (.DOCX)",
                data=st.session_state["teacher_docx_bytes"],
                file_name=st.session_state.get("teacher_docx_name", f"{g_out_base}.docx"),
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
                key="dl_teacher_docx"
            )
        if st.session_state.get("teacher_pdf_bytes"):
            st.download_button(
                label="📥 TẢI FILE PDF (.PDF)",
                data=st.session_state["teacher_pdf_bytes"],
                file_name=st.session_state.get("teacher_pdf_name", f"{g_out_base}.pdf"),
                mime="application/pdf",
                use_container_width=True,
                key="dl_teacher_pdf"
            )
        if st.session_state.get("teacher_pdf_error"):
            st.error(st.session_state["teacher_pdf_error"])

