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
    page_title="Tạo Thẻ Học Viên Tự Động - Nguyễn Trình",
    page_icon="🪪",
    layout="wide"
)

MAX_IMAGE_SIDE = 1800

if "uploader_key" not in st.session_state:
    st.session_state["uploader_key"] = 0

def reset_all_uploads():
    st.session_state["uploader_key"] += 1
    st.session_state.pop("docx_bytes", None)
    st.session_state.pop("docx_name", None)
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

def clean_course_label(raw_val: str) -> str:
    s = re.sub(r"\s+", " ", str(raw_val or "")).strip()
    if not s or s.lower() == "nan":
        return "CE-16"
    s = re.sub(r"\.20\d{2}$", "", s)
    s = s.replace(".", "-").upper()
    s = re.sub(r"\s+(T2|T3|T4|T5|T6|T7|CN).*$", "", s, flags=re.IGNORECASE).strip()
    return s

# ==========================================
# 2. CẮT LỀ SCAN, NẮN GÓC 2 MẮT & ZOOM VỪA KHUNG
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

def trim_scan_border(img: np.ndarray, white_threshold: int = 232) -> np.ndarray:
    """Cắt mạnh lề scan sáng/trắng và viền thừa xung quanh ảnh thẻ."""
    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)

    # Tìm khung chữ nhật lớn nhất có độ tương phản rõ (bỏ lề trắng scan)
    edges = cv2.Canny(blur, 35, 120)
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (11, 11))
    closed = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, kernel, iterations=2)
    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    best_box = None
    best_score = 0.0
    for c in contours:
        x, y, bw, bh = cv2.boundingRect(c)
        area_ratio = (bw * bh) / float(max(w * h, 1))
        aspect = bw / float(max(bh, 1))
        if 0.30 < area_ratio < 0.96 and 0.45 < aspect < 1.15:
            score = area_ratio * (1.0 - abs(aspect - 0.68))
            if score > best_score:
                best_score = score
                best_box = (x, y, bw, bh)

    if best_box is not None:
        x, y, bw, bh = best_box
        pad_x = int(bw * 0.015)
        pad_y = int(bh * 0.015)
        x1 = max(0, x - pad_x)
        y1 = max(0, y - pad_y)
        x2 = min(w, x + bw + pad_x)
        y2 = min(h, y + bh + pad_y)
        if (x2 - x1) > w * 0.35 and (y2 - y1) > h * 0.35:
            img = img[y1:y2, x1:x2]
            gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

    # Cắt tiếp phần viền trắng sát mép nếu còn
    mask = gray < white_threshold
    coords = cv2.findNonZero(mask.astype(np.uint8))
    if coords is not None:
        x, y, bw, bh = cv2.boundingRect(coords)
        h2, w2 = img.shape[:2]
        if bw > w2 * 0.35 and bh > h2 * 0.35:
            img = img[y:y + bh, x:x + bw]
    return img

def estimate_eye_tilt_angle(img: np.ndarray, face_cascade):
    if face_cascade is None:
        return None
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    h, w = gray.shape[:2]
    faces = face_cascade.detectMultiScale(
        gray, scaleFactor=1.1, minNeighbors=6, minSize=(int(w * 0.18), int(h * 0.18))
    )
    if len(faces) == 0:
        return None

    fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])
    eye_cascade = get_cached_eye_cascade()
    if eye_cascade is None:
        return None

    y_start = fy + int(fh * 0.18)
    y_end = fy + int(fh * 0.55)
    upper_face = gray[y_start:y_end, fx:fx + fw]
    if upper_face.size == 0:
        return None

    eyes = eye_cascade.detectMultiScale(
        upper_face, scaleFactor=1.1, minNeighbors=5, minSize=(int(fw * 0.12), int(fh * 0.07))
    )
    if len(eyes) < 2:
        return None

    eyes = sorted(eyes, key=lambda e: e[2] * e[3], reverse=True)
    e1, e2 = eyes[0], eyes[1]
    area_ratio = min(e1[2] * e1[3], e2[2] * e2[3]) / float(max(e1[2] * e1[3], e2[2] * e2[3], 1))
    if area_ratio < 0.35:
        return None

    left_eye, right_eye = (e1, e2) if e1[0] < e2[0] else (e2, e1)
    c1 = (fx + left_eye[0] + left_eye[2] / 2.0, y_start + left_eye[1] + left_eye[3] / 2.0)
    c2 = (fx + right_eye[0] + right_eye[2] / 2.0, y_start + right_eye[1] + right_eye[3] / 2.0)

    dx = c2[0] - c1[0]
    if dx < fw * 0.22:
        return None

    angle_deg = float(np.degrees(np.arctan2(c2[1] - c1[1], dx)))
    if abs(angle_deg) > 18.0:
        return None
    return angle_deg

def crop_to_target_ratio(
    img: np.ndarray,
    target_w_px: int,
    target_h_px: int,
    face_cascade,
    face_zoom_mode: str = "Khít mặt & vai"
) -> np.ndarray:
    ch, cw = img.shape[:2]
    target_ratio = target_w_px / float(target_h_px)

    if face_zoom_mode != "Giữ nguyên tỉ lệ" and face_cascade is not None:
        f_gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        faces = face_cascade.detectMultiScale(
            f_gray, scaleFactor=1.1, minNeighbors=5, minSize=(int(cw * 0.14), int(ch * 0.14))
        )
        if len(faces) > 0:
            fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])
            face_cx = fx + fw / 2.0
            # Hệ số chiều cao khung so với chiều cao mặt
            scale_h = 2.25 if face_zoom_mode == "Khít mặt & vai" else 1.85
            ideal_h = int(fh * scale_h)
            ideal_w = int(ideal_h * target_ratio)

            # Cho phép crop rộng hơn khung nếu cần căn giữa khuôn mặt, bù nền trắng
            crop_w = min(cw, max(ideal_w, int(fw * 1.65)))
            crop_h = int(crop_w / target_ratio)
            if crop_h > ch:
                crop_h = ch
                crop_w = int(crop_h * target_ratio)

            x1 = int(np.clip(face_cx - crop_w / 2.0, 0, max(0, cw - crop_w)))
            y1 = int(np.clip((fy + fh * 0.46) - crop_h * 0.38, 0, max(0, ch - crop_h)))
            cropped = img[y1:y1 + crop_h, x1:x1 + crop_w]
            return cv2.resize(cropped, (target_w_px, target_h_px), interpolation=cv2.INTER_LANCZOS4)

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

    return cv2.resize(cropped, (target_w_px, target_h_px), interpolation=cv2.INTER_LANCZOS4)

def auto_straighten_and_crop(
    pil_img: Image.Image,
    target_w_px=632,
    target_h_px=960,
    auto_trim_scan=True,
    smart_straight_only=True,
    trim_border=True,
    white_threshold=232,
    face_zoom_mode="Khít mặt & vai"
):
    work_img = pil_img.convert("RGB")
    if max(work_img.size) > MAX_IMAGE_SIDE:
        work_img = work_img.copy()
        work_img.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE), Image.Resampling.LANCZOS)

    img = cv2.cvtColor(np.array(work_img), cv2.COLOR_RGB2BGR)
    if trim_border:
        img = trim_scan_border(img, white_threshold=white_threshold)

    face_cascade = get_cached_face_cascade() if (auto_trim_scan or face_zoom_mode != "Giữ nguyên tỉ lệ") else None
    eye_angle = estimate_eye_tilt_angle(img, face_cascade) if auto_trim_scan else None
    tilt_angle = eye_angle if eye_angle is not None else 0.0

    did_rotate = False
    if auto_trim_scan and not (smart_straight_only and abs(tilt_angle) < 2.2) and abs(tilt_angle) >= 2.2:
        img = rotate_image_white_bg(img, tilt_angle)
        if trim_border:
            img = trim_scan_border(img, white_threshold=white_threshold)
        did_rotate = True

    resized = crop_to_target_ratio(img, target_w_px, target_h_px, face_cascade, face_zoom_mode=face_zoom_mode)
    label = f"Đã nắn {tilt_angle:+.1f}° & zoom" if did_rotate else face_zoom_mode
    return Image.fromarray(cv2.cvtColor(resized, cv2.COLOR_BGR2RGB)), label

# ==========================================
# 3. ĐỌC FILE EXCEL LINH HOẠT
# ==========================================
def load_student_excel(excel_bytes: bytes, sheet_name: str) -> pd.DataFrame:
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
    for key in ["hạng đào tạo", "khóa học", "hạng", "khóa"]:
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
        result["Hạng_Khóa"] = raw_class.apply(clean_course_label)
    else:
        result["Hạng_Khóa"] = "CE-16"

    result.reset_index(drop=True, inplace=True)
    return result

@st.cache_data(show_spinner=False)
def cached_crop_image(
    img_bytes: bytes,
    target_w_px: int,
    target_h_px: int,
    auto_trim_scan: bool,
    smart_straight_only: bool,
    trim_border: bool,
    white_threshold: int,
    face_zoom_mode: str
):
    pil = Image.open(io.BytesIO(img_bytes))
    out_pil, mode_label = auto_straighten_and_crop(
        pil,
        target_w_px=target_w_px,
        target_h_px=target_h_px,
        auto_trim_scan=auto_trim_scan,
        smart_straight_only=smart_straight_only,
        trim_border=trim_border,
        white_threshold=white_threshold,
        face_zoom_mode=face_zoom_mode,
    )
    buf = io.BytesIO()
    out_pil.save(buf, format="JPEG", quality=93)
    return buf.getvalue(), mode_label

# ==========================================
# 4. TẠO FILE WORD (DOCX) CỐ ĐỊNH KHUNG & ẢNH KHỚP KHUNG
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

def build_cards_docx(cards_data: list, course_override: str = "") -> bytes:
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(0.50)
    sec.bottom_margin = Cm(0.50)
    sec.left_margin = Cm(0.30)
    sec.right_margin = Cm(0.30)

    img_cell_w = 3.20
    txt_cell_w = 6.80
    card_w = img_cell_w + txt_cell_w
    gap_w = 0.40
    head_h = 1.05
    body_h = 4.85

    pic_w = 3.16
    pic_h = 4.80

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
                clean_course_label(course_override)
                if course_override.strip()
                else clean_course_label(student["course"])
            )

            set_cell_border(c_head, top=b_solid, left=b_solid, right=b_solid, bottom=b_solid)
            set_cell_fill(c_head, "FFFFFF")
            set_cell_margins(c_head, top=15, bottom=15, left=35, right=35)
            c_head.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p1 = c_head.paragraphs[0]
            p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p1.paragraph_format.space_before = Pt(0)
            p1.paragraph_format.space_after = Pt(0)
            p1.paragraph_format.line_spacing = 1.0
            set_paragraph_keep_with_next(p1, keep_next=True, keep_together=True)
            r1 = p1.add_run("TRUNG TÂM GDNN VÀ SHLX")
            r1.font.name = "Times New Roman"
            r1.font.size = Pt(10)
            r1.bold = False

            p2 = c_head.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p2.paragraph_format.space_before = Pt(0)
            p2.paragraph_format.space_after = Pt(0)
            p2.paragraph_format.line_spacing = 1.0
            set_paragraph_keep_with_next(p2, keep_next=True, keep_together=True)
            r2 = p2.add_run("NGUYỄN TRÌNH")
            r2.font.name = "Times New Roman"
            r2.font.size = Pt(10)
            r2.bold = False

            set_cell_border(c_img, top=b_solid, left=b_solid, bottom=b_solid, right=b_solid)
            set_cell_fill(c_img, "FFFFFF")
            set_cell_margins(c_img, top=0, bottom=0, left=0, right=0)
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
            set_cell_margins(c_txt, top=30, bottom=30, left=45, right=45)
            c_txt.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p_t1 = c_txt.paragraphs[0]
            p_t1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t1.paragraph_format.space_before = Pt(0)
            p_t1.paragraph_format.space_after = Pt(6)
            set_paragraph_keep_with_next(p_t1, keep_next=True, keep_together=True)
            rt1 = p_t1.add_run("HỌC VIÊN TẬP LÁI XE")
            rt1.font.name = "Times New Roman"
            rt1.font.size = Pt(13)
            rt1.bold = True

            name_font_pt = 15.0 if len(full_name) <= 17 else (13.0 if len(full_name) <= 22 else 11.5)
            p_t2 = c_txt.add_paragraph()
            p_t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t2.paragraph_format.space_before = Pt(0)
            p_t2.paragraph_format.space_after = Pt(6)
            set_paragraph_keep_with_next(p_t2, keep_next=True, keep_together=True)
            rt2 = p_t2.add_run(full_name)
            rt2.font.name = "Times New Roman"
            rt2.font.size = Pt(name_font_pt)
            rt2.bold = True
            rt2.font.color.rgb = RGBColor(0, 0, 0)

            hang_full = f"TẬP LÁI XE HẠNG: {hang_text}"
            hang_font_pt = 12.5 if len(hang_full) <= 23 else 11.0
            p_t3 = c_txt.add_paragraph()
            p_t3.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t3.paragraph_format.space_before = Pt(0)
            p_t3.paragraph_format.space_after = Pt(0)
            set_paragraph_keep_with_next(p_t3, keep_next=False, keep_together=True)
            rt3 = p_t3.add_run(hang_full)
            rt3.font.name = "Times New Roman"
            rt3.font.size = Pt(hang_font_pt)
            rt3.bold = True

        p_spacer = doc.add_paragraph()
        p_spacer.paragraph_format.space_before = Pt(0)
        p_spacer.paragraph_format.space_after = Pt(3)
        p_spacer.paragraph_format.line_spacing = 1.0
        r_sp = p_spacer.add_run()
        r_sp.font.size = Pt(2)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

# ==========================================
# 5. GIAO DIỆN STREAMLIT
# ==========================================
col_title, col_reset = st.columns([4, 1])
with col_title:
    st.title("🪪 TẠO THẺ HỌC VIÊN TẬP LÁI XE TỰ ĐỘNG")
    st.caption("Tự động đọc danh sách Excel • Cắt lề scan • Zoom mặt/vai vừa khung thẻ")
with col_reset:
    st.write("")
    st.button("🔄 Làm mới / Thêm danh sách khác", on_click=reset_all_uploads, use_container_width=True)

with st.sidebar:
    st.header("⚙️ Cấu hình xử lý")
    course_override = st.text_input(
        "Tên Hạng / Khóa in trên thẻ (Để trống = tự lấy từ Excel)",
        value="",
        placeholder="Ví dụ: CE-16 hoặc B01-K19"
    )
    face_zoom_mode = st.selectbox(
        "Chế độ canh khung ảnh",
        ["Khít mặt & vai", "Zoom sát khuôn mặt", "Giữ nguyên tỉ lệ"],
        index=0
    )
    trim_border = st.checkbox("Tự cắt lề scan & viền trắng thừa", value=True)
    white_threshold = st.slider("Ngưỡng cắt lề trắng scan", min_value=200, max_value=250, value=232, step=2)
    smart_straight_only = st.checkbox("Chỉ nắn khi mắt nghiêng rõ (bỏ qua ảnh đã ngay)", value=True)
    auto_trim = st.checkbox("Tự động nắn độ nghiêng theo 2 mắt", value=True)
    only_matched = st.checkbox("Chỉ xuất những học viên đã có ảnh", value=False)

col1, col2 = st.columns(2)

with col1:
    st.subheader("1️⃣ Tải danh sách Excel")
    excel_file = st.file_uploader(
        "Chọn file Excel (.xlsx, .xls)",
        type=["xlsx", "xls"],
        key=f"excel_uploader_{st.session_state['uploader_key']}"
    )
    selected_sheet = None
    df_students = pd.DataFrame()

    if excel_file:
        excel_bytes = excel_file.getvalue()
        xls = pd.ExcelFile(io.BytesIO(excel_bytes))
        default_idx = 0
        for idx, s in enumerate(xls.sheet_names):
            if s.lower() in ["danh_sach", "phan_cong_gv"]:
                default_idx = idx
                break
        selected_sheet = st.selectbox("Chọn Sheet danh sách:", xls.sheet_names, index=default_idx)
        df_students = load_student_excel(excel_bytes, selected_sheet)
        st.success(f"Đã đọc được **{len(df_students)}** học viên từ sheet `{selected_sheet}`.")

with col2:
    st.subheader("2️⃣ Tải thư mục ảnh học viên")
    uploaded_files = st.file_uploader(
        "Chọn nhiều file ảnh (JPG, PNG, WEBP) hoặc 1 file ZIP nén thư mục ảnh",
        type=["jpg", "jpeg", "png", "webp", "zip"],
        accept_multiple_files=True,
        key=f"img_uploader_{st.session_state['uploader_key']}"
    )

image_dict_exact = {}
image_dict_no_accent = {}

if uploaded_files:
    for uf in uploaded_files:
        raw_bytes = uf.getvalue()
        if uf.name.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(raw_bytes)) as z:
                for zname in z.namelist():
                    if zname.lower().endswith((".jpg", ".jpeg", ".png", ".webp")) and not os.path.basename(zname).startswith("."):
                        base_name = os.path.basename(zname)
                        norm = normalize_name(base_name)
                        zbytes = z.read(zname)
                        image_dict_exact[norm] = (base_name, zbytes)
                        image_dict_no_accent[remove_accents(norm)] = (base_name, zbytes)
        else:
            norm = normalize_name(uf.name)
            image_dict_exact[norm] = (uf.name, raw_bytes)
            image_dict_no_accent[remove_accents(norm)] = (uf.name, raw_bytes)

    st.info(f"📸 Đã nạp **{len(image_dict_exact)}** ảnh học viên sẵn sàng ghép tự động.")

if not df_students.empty:
    st.divider()
    st.subheader("3️⃣ Kiểm tra ghép ảnh & Xuất file Word in thẻ")

    cards_data = []
    matched_count = 0

    for _, row in df_students.iterrows():
        st_name = row["Họ và tên"]
        st_course = row["Hạng_Khóa"]
        norm_st = normalize_name(st_name)

        matched_entry = image_dict_exact.get(norm_st) or image_dict_no_accent.get(remove_accents(norm_st))
        if matched_entry:
            matched_count += 1
            raw_filename, raw_bytes = matched_entry
            cropped_bytes, mode_label = cached_crop_image(
                raw_bytes,
                target_w_px=632,
                target_h_px=960,
                auto_trim_scan=auto_trim,
                smart_straight_only=smart_straight_only,
                trim_border=trim_border,
                white_threshold=white_threshold,
                face_zoom_mode=face_zoom_mode
            )
            cards_data.append({
                "name": st_name,
                "course": st_course,
                "file": raw_filename,
                "image_bytes": cropped_bytes,
                "mode": mode_label,
                "status": "✅ Đã ghép"
            })
        elif not only_matched:
            cards_data.append({
                "name": st_name,
                "course": st_course,
                "file": "—",
                "image_bytes": None,
                "mode": "—",
                "status": "⚠️ Thiếu ảnh"
            })

    c_stat1, c_stat2, c_stat3 = st.columns(3)
    c_stat1.metric("Tổng học viên trong Excel", len(df_students))
    c_stat2.metric("Đã ghép khớp ảnh", matched_count)
    c_stat3.metric("Chưa có ảnh", len(df_students) - matched_count)

    summary_df = pd.DataFrame([
        {
            "STT": idx + 1,
            "Họ và tên": c["name"],
            "Hạng/Khóa": clean_course_label(course_override) if course_override.strip() else clean_course_label(c["course"]),
            "File ảnh khớp": c["file"],
            "Xử lý ảnh": c["mode"],
            "Trạng thái": c["status"]
        }
        for idx, c in enumerate(cards_data)
    ])
    st.dataframe(summary_df, use_container_width=True, height=250)

    preview_items = [c for c in cards_data if c.get("image_bytes")][:6]
    if preview_items:
        st.write("**Xem trước ảnh sau khi cắt lề & zoom:**")
        cols = st.columns(len(preview_items))
        for col, item in zip(cols, preview_items):
            with col:
                st.image(
                    item["image_bytes"],
                    caption=f"{item['name']} ({item['mode']})",
                    use_container_width=True
                )

    if cards_data:
        out_name = f"THE_HOC_VIEN_{(course_override or selected_sheet).replace(' ', '_')}.docx"
        if st.button("🛠️ TẠO FILE WORD (.DOCX)", type="primary", use_container_width=True):
            with st.spinner("Đang dựng file Word..."):
                st.session_state["docx_bytes"] = build_cards_docx(cards_data, course_override=course_override)
                st.session_state["docx_name"] = out_name

        if st.session_state.get("docx_bytes"):
            st.download_button(
                label="📥 TẢI FILE WORD (.DOCX) ĐỂ IN THẺ NGAY",
                data=st.session_state["docx_bytes"],
                file_name=st.session_state.get("docx_name", out_name),
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
