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
# 2. TỰ ĐỘNG NHẬN DIỆN ĐỘ NGHIÊNG, XOAY THẲNG & CROP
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
        ratio = area / float(w * h)
        aspect = bw / float(max(bh, 1))
        if 0.25 < ratio < 0.92 and 0.50 < aspect < 0.95 and area > best_area:
            best_area = area
            best_rect = (c, (x, y, bw, bh))
    return best_rect

def estimate_skew_angle(img: np.ndarray):
    found = detect_inner_photo_rect(img)
    if found is None:
        return 0.0, None
    c, (x, y, bw, bh) = found
    rect = cv2.minAreaRect(c)
    (_, _), (rw, rh), angle = rect
    skew = angle if rw < rh else angle + 90
    if skew > 45:
        skew -= 90
    elif skew < -45:
        skew += 90
    return float(skew), (x, y, bw, bh)

def estimate_eye_tilt_angle(img: np.ndarray, face_cascade):
    """Trả về góc xoay (độ) để đưa 2 mắt về nằm ngang. None nếu không đủ tin cậy."""
    if face_cascade is None:
        return None
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    h, w = gray.shape[:2]
    faces = face_cascade.detectMultiScale(
        gray, scaleFactor=1.1, minNeighbors=5, minSize=(int(w * 0.16), int(h * 0.16))
    )
    if len(faces) == 0:
        return None

    fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])
    eye_cascade = get_cached_eye_cascade()
    if eye_cascade is None:
        return None

    upper_face = gray[fy:fy + int(fh * 0.62), fx:fx + fw]
    eyes = eye_cascade.detectMultiScale(
        upper_face, scaleFactor=1.1, minNeighbors=4, minSize=(int(fw * 0.12), int(fh * 0.08))
    )
    if len(eyes) < 2:
        return None

    eyes = sorted(eyes, key=lambda e: e[2] * e[3], reverse=True)[:2]
    eyes = sorted(eyes, key=lambda e: e[0])
    (x1, y1, w1, h1), (x2, y2, w2, h2) = eyes
    c1 = (fx + x1 + w1 / 2.0, fy + y1 + h1 / 2.0)
    c2 = (fx + x2 + w2 / 2.0, fy + y2 + h2 / 2.0)

    dx = c2[0] - c1[0]
    if dx < fw * 0.18:
        return None

    angle_deg = float(np.degrees(np.arctan2(c2[1] - c1[1], dx)))
    if abs(angle_deg) > 35.0:
        return None
    return angle_deg

def crop_to_target_ratio(img: np.ndarray, target_w_px: int, target_h_px: int, face_cascade, face_center: bool) -> np.ndarray:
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

            ideal_h = int(fh * 2.38)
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

    return cv2.resize(cropped, (target_w_px, target_h_px), interpolation=cv2.INTER_LANCZOS4)

def auto_straighten_and_crop(
    pil_img: Image.Image,
    target_w_px=584,
    target_h_px=932,
    auto_trim_scan=True,
    face_center=True,
    smart_straight_only=True
):
    """Trả về (ảnh_đã_xử_lý, trạng_thái_xoay_nắn)."""
    work_img = pil_img.convert("RGB")
    if max(work_img.size) > MAX_IMAGE_SIDE:
        work_img = work_img.copy()
        work_img.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE), Image.Resampling.LANCZOS)

    img = cv2.cvtColor(np.array(work_img), cv2.COLOR_RGB2BGR)
    face_cascade = get_cached_face_cascade() if (face_center or smart_straight_only or auto_trim_scan) else None

    eye_angle = estimate_eye_tilt_angle(img, face_cascade)
    skew_contour, _ = estimate_skew_angle(img)

    tilt_angle = eye_angle if eye_angle is not None else (skew_contour if abs(skew_contour) >= 1.5 else 0.0)

    if smart_straight_only and abs(tilt_angle) < 1.8:
        resized = crop_to_target_ratio(img, target_w_px, target_h_px, None, face_center=False)
        return Image.fromarray(cv2.cvtColor(resized, cv2.COLOR_BGR2RGB)), "Giữ nguyên (đã ngay)"

    did_fix = False
    if auto_trim_scan and abs(tilt_angle) >= 1.2:
        img = rotate_image_white_bg(img, tilt_angle)
        did_fix = True

    resized = crop_to_target_ratio(img, target_w_px, target_h_px, face_cascade, face_center=face_center)
    mode_label = f"Đã nắn {tilt_angle:+.1f}°" if did_fix else "Đã căn lại khung"
    return Image.fromarray(cv2.cvtColor(resized, cv2.COLOR_BGR2RGB)), mode_label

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
    face_center: bool,
    smart_straight_only: bool
):
    pil = Image.open(io.BytesIO(img_bytes))
    out_pil, mode_label = auto_straighten_and_crop(
        pil,
        target_w_px=target_w_px,
        target_h_px=target_h_px,
        auto_trim_scan=auto_trim_scan,
        face_center=face_center,
        smart_straight_only=smart_straight_only,
    )
    buf = io.BytesIO()
    out_pil.save(buf, format="JPEG", quality=92)
    return buf.getvalue(), mode_label

# ==========================================
# 4. TẠO FILE WORD (DOCX) CỐ ĐỊNH KHUNG & KHÔNG ĐÈ VIỀN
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
    card_w = img_cell_w + txt_cell_w  # 10.0 cm = 100 mm
    gap_w = 0.40
    head_h = 1.05
    body_h = 4.85  # Tăng thêm 2 mm (+0.2 cm) so với 4.65 cm

    pic_w = 3.06
    pic_h = 4.72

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
            set_cell_margins(c_img, top=20, bottom=20, left=20, right=20)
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
st.title("🪪 TẠO THẺ HỌC VIÊN TẬP LÁI XE TỰ ĐỘNG")
st.caption("Tự động đọc danh sách Excel • Quét khớp tên ảnh • Nhận diện ảnh ngay giữ nguyên, ảnh lệch mới xoay & nắn")

with st.sidebar:
    st.header("⚙️ Cấu hình xử lý")
    course_override = st.text_input(
        "Tên Hạng / Khóa in trên thẻ (Để trống = tự lấy từ Excel)",
        value="",
        placeholder="Ví dụ: CE-16 hoặc B01-K19"
    )
    smart_straight_only = st.checkbox(
        "Ảnh đã ngay giữ nguyên (không xoay/nắn), lệch mới xử lý",
        value=True
    )
    auto_trim = st.checkbox("Tự động nắn độ nghiêng ảnh xéo", value=True)
    face_center = st.checkbox("Tự động nhận diện khuôn mặt để căn chuẩn", value=True)
    only_matched = st.checkbox("Chỉ xuất những học viên đã có ảnh", value=False)

col1, col2 = st.columns(2)

with col1:
    st.subheader("1️⃣ Tải danh sách Excel")
    excel_file = st.file_uploader("Chọn file Excel (.xlsx, .xls)", type=["xlsx", "xls"])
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
        accept_multiple_files=True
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
                target_w_px=584,
                target_h_px=932,
                auto_trim_scan=auto_trim,
                face_center=face_center,
                smart_straight_only=smart_straight_only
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
        st.write("**Xem trước ảnh sau khi kiểm tra độ ngay/lệch:**")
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
