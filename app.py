import io
import os
import re
import unicodedata
from difflib import SequenceMatcher
import zipfile
import tempfile
import cv2
import numpy as np
import pandas as pd
import streamlit as st
from PIL import Image, ImageOps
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
        return ""
    s = re.sub(r"\.20\d{2}$", "", s)
    s = s.replace(".", "-").upper()
    s = re.sub(r"\s+(T2|T3|T4|T5|T6|T7|CN).*$", "", s, flags=re.IGNORECASE).strip()
    return s

# ==========================================
# 2. TỰ ĐỘNG XOAY THẲNG & CROP CHUẨN KHUNG ẢNH THẺ
# ==========================================
def load_face_cascade():
    data_obj = getattr(cv2, "data", None)
    cascade_dir = getattr(data_obj, "haarcascades", None) if data_obj is not None else None
    candidates = []
    if cascade_dir:
        candidates.append(os.path.join(cascade_dir, "haarcascade_frontalface_default.xml"))
    candidates.append("haarcascade_frontalface_default.xml")

    for path in candidates:
        if path and os.path.exists(path):
            cascade = cv2.CascadeClassifier(path)
            if not cascade.empty():
                return cascade
    return None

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

def auto_straighten_and_crop(
    pil_img: Image.Image,
    target_w_px=584,
    target_h_px=892,
    auto_trim_scan=True,
    face_center=True
) -> Image.Image:
    img = cv2.cvtColor(np.array(pil_img.convert("RGB")), cv2.COLOR_RGB2BGR)
    h, w = img.shape[:2]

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

            if 0.3 <= abs(skew) <= 25.0:
                img = rotate_image_white_bg(img, skew)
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

    ch, cw = img.shape[:2]
    target_ratio = target_w_px / float(target_h_px)
    cropped = None

    if face_center:
        face_cascade = load_face_cascade()
        if face_cascade is not None:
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

    resized = cv2.resize(cropped, (target_w_px, target_h_px), interpolation=cv2.INTER_LANCZOS4)
    return Image.fromarray(cv2.cvtColor(resized, cv2.COLOR_BGR2RGB))

# ==========================================
# NHẬN DIỆN ĐỊNH DẠNG EXCEL THẬT + CHUẨN HÓA HẠNG/KHÓA
# ==========================================
OLE_XLS_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")


def get_uploaded_bytes(uploaded_excel) -> bytes:
    uploaded_excel.seek(0)
    return uploaded_excel.getvalue()


def detect_excel_engine(uploaded_excel):
    """Nhận diện theo chữ ký file, không chỉ dựa vào phần mở rộng."""
    data = get_uploaded_bytes(uploaded_excel)
    if data.startswith(OLE_XLS_SIGNATURE):
        return "xlrd"
    if data.startswith(b"PK\x03\x04"):
        return "openpyxl"
    suffix = os.path.splitext(getattr(uploaded_excel, "name", ""))[1].lower()
    if suffix == ".xls":
        return "xlrd"
    if suffix in (".xlsx", ".xlsm"):
        return "openpyxl"
    raise ValueError("Không nhận diện được định dạng Excel. Hãy tải file .xls hoặc .xlsx hợp lệ.")


def infer_rank_course(text):
    """Đọc nhãn như C1.K22.2026, B.K19.2026, B01-K19, CE.K18."""
    value = str(text or "").upper()
    value = value.replace("_", " ").replace(".", " ").replace("-", " ")
    match = re.search(r"(?<![A-Z0-9])(B01|C1|CE|B1|A1|B|C|D)\s+K\s*(\d+)\b", value)
    if match:
        return match.group(1), f"K{match.group(2)}"
    match = re.search(r"(?<![A-Z0-9])(B01|C1|CE|B1|A1|B|C|D)\s+(?:KHOA|KHÓA)\s*(\d+)\b", value)
    if match:
        return match.group(1), f"K{match.group(2)}"
    return "", ""


def extract_rank_code(value):
    text = str(value or "").strip().upper()
    if not text or text.lower() == "nan":
        return ""
    token = re.split(r"[.\s_-]", text, maxsplit=1)[0]
    return token if re.fullmatch(r"(B01|C1|CE|B1|A1|B|C|D)", token) else ""


def extract_cohort_code(value):
    text = str(value or "").strip().upper()
    if not text or text.lower() == "nan":
        return ""
    match = re.search(r"\bK\s*[-._ ]?\s*(\d+)\b", text)
    return f"K{match.group(1)}" if match else ""


def find_excel_title_text(raw_df):
    parts = []
    for _, row in raw_df.head(8).iterrows():
        parts.extend(str(v) for v in row.values if pd.notna(v))
    return " ".join(parts)


# ==========================================
# 3. ĐỌC FILE EXCEL LINH HOẠT
# ==========================================
def load_student_excel(uploaded_excel, sheet_name: str, engine=None) -> pd.DataFrame:
    file_bytes = get_uploaded_bytes(uploaded_excel)
    engine = engine or detect_excel_engine(uploaded_excel)

    try:
        df_raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name,
                               header=None, engine=engine)
    except ImportError as exc:
        if engine == "xlrd":
            raise RuntimeError(
                "File này là Excel .xls cũ nhưng môi trường chưa có xlrd. "
                "Hãy cập nhật requirements.txt có xlrd==2.0.2 rồi khởi động lại app."
            ) from exc
        raise

    header_row = None
    for idx, row in df_raw.iterrows():
        row_str = " ".join([str(v).lower() for v in row.values if pd.notna(v)])
        if any(key in row_str for key in ("họ tên", "họ và tên", "họ tên học viên")):
            header_row = idx
            break
    if header_row is None:
        return pd.DataFrame(columns=["Họ và tên", "Hạng_Khóa", "Hạng_Mã", "Khóa_Mã"])

    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name,
                       header=header_row, engine=engine)
    df.columns = [str(c).strip() for c in df.columns]

    name_col = next(
        (c for c in df.columns
         if any(key in c.lower() for key in ("họ tên", "họ và tên"))),
        None
    )
    if not name_col:
        return pd.DataFrame(columns=["Họ và tên", "Hạng_Khóa", "Hạng_Mã", "Khóa_Mã"])

    rank_col = next((c for c in df.columns if "hạng đào tạo" in c.lower()), None)
    if rank_col is None:
        rank_col = next((c for c in df.columns if c.strip().lower() in ("hạng", "hạng học")), None)
    cohort_col = next((c for c in df.columns if "khóa học" in c.lower()), None)
    if cohort_col is None:
        cohort_col = next((c for c in df.columns if c.strip().lower() in ("khóa", "khóa đào tạo")), None)

    title_text = find_excel_title_text(df_raw)
    filename = getattr(uploaded_excel, "name", "")
    fallback_rank, fallback_cohort = infer_rank_course(f"{filename} {title_text}")

    names = df[name_col].fillna("").astype(str).str.strip().str.upper()
    result = pd.DataFrame({"Họ và tên": names})
    result = result[result["Họ và tên"].ne("") & result["Họ và tên"].str.lower().ne("nan")].copy()

    if rank_col:
        raw_rank = df.loc[result.index, rank_col].fillna("").astype(str).str.strip()
        rank_codes = raw_rank.apply(extract_rank_code)
    else:
        rank_codes = pd.Series("", index=result.index, dtype="object")
    if cohort_col:
        raw_cohort = df.loc[result.index, cohort_col].fillna("").astype(str).str.strip()
        cohort_codes = raw_cohort.apply(extract_cohort_code)
    else:
        cohort_codes = pd.Series("", index=result.index, dtype="object")

    if fallback_rank:
        rank_codes = rank_codes.replace("", fallback_rank)
    if fallback_cohort:
        cohort_codes = cohort_codes.replace("", fallback_cohort)

    result["Hạng_Mã"] = rank_codes
    result["Khóa_Mã"] = cohort_codes
    result["Hạng_Khóa"] = [
        f"{rank}-{cohort}".strip("-") if rank or cohort else ""
        for rank, cohort in zip(rank_codes, cohort_codes)
    ]
    result.reset_index(drop=True, inplace=True)
    return result


def get_default_student_sheet(sheet_names):
    """Ưu tiên danh_sach vì thường có đủ Hạng đào tạo và Khóa học."""
    preferred = ["danh_sach", "ce", "c1", "phan_cong_gv", "phan_cong"]
    lowered = {str(name).lower(): i for i, name in enumerate(sheet_names)}
    for name in preferred:
        if name in lowered:
            return lowered[name]
    for i, name in enumerate(sheet_names):
        low = str(name).lower()
        if not any(k in low for k in ("gv", "xe", "teacher", "vehicle")):
            return i
    return 0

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

def build_cards_docx(cards_data: list, course_override: str = "") -> io.BytesIO:
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(0.75)
    sec.bottom_margin = Cm(0.75)
    sec.left_margin = Cm(0.8)
    sec.right_margin = Cm(0.8)

    img_cell_w = 3.04
    txt_cell_w = 6.96  # Chiều ngang tổng thẻ 100 mm (3,04 + 6,96 cm)
    card_w = img_cell_w + txt_cell_w
    gap_w = 0.80
    body_h = 4.80  # Tăng chiều cao phần thân thêm 2 mm

    pic_w = 2.92
    pic_h = 4.66  # Tăng ảnh theo chiều cao khung mới thêm 2 mm

    table = doc.add_table(rows=0, cols=5)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_fixed_table_layout(table, [img_cell_w, txt_cell_w, gap_w, img_cell_w, txt_cell_w])

    b_solid = {"sz": 8, "val": "single", "color": "000000", "space": 0}
    b_none = {"sz": 0, "val": "none", "color": "auto", "space": 0}

    for i in range(0, len(cards_data), 2):
        r_head = table.add_row()
        r_body = table.add_row()
        prevent_row_split(r_head)
        prevent_row_split(r_body)
        set_exact_row_height(r_head, 1.15)
        set_exact_row_height(r_body, body_h)

        set_cell_width_dxa(r_head.cells[2], gap_w)
        set_cell_width_dxa(r_body.cells[2], gap_w)
        set_cell_border(r_head.cells[2], top=b_none, bottom=b_none, left=b_none, right=b_none)
        set_cell_border(r_body.cells[2], top=b_none, bottom=b_none, left=b_none, right=b_none)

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
            hang_text = clean_course_label(course_override) if course_override.strip() else clean_course_label(student["course"])

            set_cell_border(c_head, top=b_solid, left=b_solid, right=b_solid, bottom=b_solid)
            set_cell_margins(c_head, top=20, bottom=20, left=40, right=40)
            c_head.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p1 = c_head.paragraphs[0]
            p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p1.paragraph_format.space_before = Pt(0)
            p1.paragraph_format.space_after = Pt(1)
            p1.paragraph_format.line_spacing = 1.05
            r1 = p1.add_run("TRUNG TÂM GDNN VÀ SHLX")
            r1.font.name = "Times New Roman"
            r1.font.size = Pt(10.5)
            r1.bold = False  # Tiêu đề trung tâm không in đậm

            p2 = c_head.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p2.paragraph_format.space_before = Pt(0)
            p2.paragraph_format.space_after = Pt(0)
            p2.paragraph_format.line_spacing = 1.05
            r2 = p2.add_run("NGUYỄN TRÌNH")
            r2.font.name = "Times New Roman"
            r2.font.size = Pt(10.5)
            r2.bold = False  # Tên trung tâm không in đậm

            set_cell_border(c_img, top=b_solid, left=b_solid, bottom=b_solid, right=b_solid)
            set_cell_margins(c_img, top=25, bottom=25, left=25, right=25)
            c_img.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p_img = c_img.paragraphs[0]
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(0)
            p_img.paragraph_format.space_after = Pt(0)
            p_img.paragraph_format.line_spacing = 1.0
            if student["image"] is not None:
                img_buf = io.BytesIO()
                student["image"].save(img_buf, format="PNG")
                img_buf.seek(0)
                p_img.add_run().add_picture(img_buf, width=Cm(pic_w), height=Cm(pic_h))
            else:
                r_noimg = p_img.add_run("(Chưa có ảnh)")
                r_noimg.font.size = Pt(9)
                r_noimg.italic = True

            set_cell_border(c_txt, top=b_solid, left=b_solid, bottom=b_solid, right=b_solid)
            set_cell_margins(c_txt, top=40, bottom=40, left=50, right=50)
            c_txt.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p_t1 = c_txt.paragraphs[0]
            p_t1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t1.paragraph_format.space_before = Pt(0)
            p_t1.paragraph_format.space_after = Pt(8)
            rt1 = p_t1.add_run("HỌC VIÊN TẬP LÁI XE")
            rt1.font.name = "Times New Roman"
            rt1.font.size = Pt(13.5)
            rt1.bold = True

            name_font_pt = 15.0 if len(full_name) <= 17 else (13.0 if len(full_name) <= 22 else 11.5)
            p_t2 = c_txt.add_paragraph()
            p_t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t2.paragraph_format.space_before = Pt(0)
            p_t2.paragraph_format.space_after = Pt(8)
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
            rt3 = p_t3.add_run(hang_full)
            rt3.font.name = "Times New Roman"
            rt3.font.size = Pt(hang_font_pt)
            rt3.bold = True

        r_gap = table.add_row()
        set_exact_row_height(r_gap, 0.28)
        for col_i, w_val in enumerate([img_cell_w, txt_cell_w, gap_w, img_cell_w, txt_cell_w]):
            set_cell_width_dxa(r_gap.cells[col_i], w_val)
            set_cell_border(r_gap.cells[col_i], top=b_none, bottom=b_none, left=b_none, right=b_none)

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out

# ==========================================
# 5. GIAO DIỆN STREAMLIT
# ==========================================
st.title("🪪 TẠO THẺ HỌC VIÊN TẬP LÁI XE TỰ ĐỘNG")
st.caption("Đọc Excel .xls/.xlsx • Chọn hạng và khóa học • Ghép ảnh theo tên • Tự chỉnh ảnh xéo")

with st.sidebar:
    st.header("⚙️ Cấu hình xử lý")
    auto_trim = st.checkbox("Tự động cắt viền scan & xoay thẳng ảnh xéo", value=True)
    face_center = st.checkbox("Tự động nhận diện khuôn mặt để căn chuẩn", value=True)
    only_matched = st.checkbox("Chỉ xuất những học viên đã có ảnh", value=False)

col1, col2 = st.columns(2)

with col1:
    st.subheader("1️⃣ Tải danh sách Excel")
    excel_file = st.file_uploader("Chọn file Excel (.xlsx, .xls)", type=["xlsx", "xls"])
    selected_sheet = None
    df_students = pd.DataFrame()
    course_override = ""

    if excel_file:
        try:
            excel_engine = detect_excel_engine(excel_file)
            excel_bytes = get_uploaded_bytes(excel_file)
            xls = pd.ExcelFile(io.BytesIO(excel_bytes), engine=excel_engine)
            default_idx = get_default_student_sheet(xls.sheet_names)
            selected_sheet = st.selectbox(
                "Chọn Sheet danh sách học viên:",
                xls.sheet_names,
                index=default_idx
            )
            file_kind = "Excel .xls cũ" if excel_engine == "xlrd" else "Excel .xlsx"
            st.caption(f"Đã nhận diện nội dung file: **{file_kind}** (không chỉ dựa vào đuôi file).")
            df_students = load_student_excel(excel_file, selected_sheet, engine=excel_engine)

            if not df_students.empty:
                st.success(f"Đã đọc được **{len(df_students)}** học viên từ sheet `{selected_sheet}`.")

                rank_options = sorted({v for v in df_students["Hạng_Mã"].dropna().astype(str) if v.strip()})
                cohort_options = sorted({v for v in df_students["Khóa_Mã"].dropna().astype(str) if v.strip()})

                if not rank_options or not cohort_options:
                    fallback_rank, fallback_cohort = infer_rank_course(excel_file.name)
                    if not rank_options and fallback_rank:
                        rank_options = [fallback_rank]
                    if not cohort_options and fallback_cohort:
                        cohort_options = [fallback_cohort]

                if rank_options or cohort_options:
                    st.markdown("**2️⃣ Chọn hạng và khóa học để in trên thẻ**")
                    rank_col_ui, cohort_col_ui = st.columns(2)
                    with rank_col_ui:
                        if rank_options:
                            chosen_rank = st.selectbox(
                                "Hạng đào tạo", rank_options, index=0,
                                key=f"rank_{excel_file.name}_{selected_sheet}"
                            )
                        else:
                            chosen_rank = st.text_input(
                                "Hạng đào tạo", value="",
                                key=f"rank_manual_{excel_file.name}_{selected_sheet}"
                            ).strip().upper()
                    with cohort_col_ui:
                        if cohort_options:
                            chosen_cohort = st.selectbox(
                                "Khóa học", cohort_options, index=0,
                                key=f"cohort_{excel_file.name}_{selected_sheet}"
                            )
                        else:
                            chosen_cohort = st.text_input(
                                "Khóa học", value="",
                                key=f"cohort_manual_{excel_file.name}_{selected_sheet}"
                            ).strip().upper()

                    # Lọc nếu một sheet chứa nhiều hạng hoặc nhiều khóa khác nhau.
                    if chosen_rank and df_students["Hạng_Mã"].nunique() > 1:
                        df_students = df_students[df_students["Hạng_Mã"].eq(chosen_rank)].copy()
                    if chosen_cohort and df_students["Khóa_Mã"].nunique() > 1:
                        df_students = df_students[df_students["Khóa_Mã"].eq(chosen_cohort)].copy()

                    course_override = f"{chosen_rank}-{chosen_cohort}".strip("-")
                    st.info(f"Nhãn sẽ in trên thẻ: **{course_override or 'Chưa chọn hạng/khóa'}**")
                else:
                    st.warning("Không tự nhận diện được hạng/khóa từ Excel hoặc tên file. Hãy nhập bên dưới.")
                    rank_manual, cohort_manual = st.columns(2)
                    with rank_manual:
                        chosen_rank = st.text_input("Hạng đào tạo", value="", key=f"rank_manual_{excel_file.name}")
                    with cohort_manual:
                        chosen_cohort = st.text_input("Khóa học", value="", key=f"cohort_manual_{excel_file.name}")
                    course_override = f"{chosen_rank.strip().upper()}-{chosen_cohort.strip().upper()}".strip("-")
            else:
                st.error("Không tìm thấy cột Họ tên/Họ và tên trong sheet đã chọn. Hãy chọn sheet danh sách khác.")
        except Exception as exc:
            st.error(f"Không đọc được file Excel: {exc}")

with col2:
    st.subheader("3️⃣ Tải thư mục ảnh học viên")
    uploaded_files = st.file_uploader(
        "Chọn ảnh JPG/PNG/WEBP, file ZIP hoặc RAR chứa thư mục ảnh",
        type=["jpg", "jpeg", "png", "webp", "zip", "rar"],
        accept_multiple_files=True
    )

# ==========================================
# 6. GHÉP ẢNH THEO TÊN + GỢI Ý GẦN ĐÚNG + SỬA THỦ CÔNG
# ==========================================
image_entries = []

def image_match_key(value):
    """Chuẩn hóa tên file/họ tên: bỏ số thứ tự, dấu tiếng Việt và ký tự thừa."""
    base = os.path.basename(str(value).replace("\\", "/"))
    base = normalize_name(base)
    base = remove_accents(base)
    base = re.sub(r"[^A-Z0-9 ]+", " ", base)
    return re.sub(r"\s+", " ", base).strip()

def similarity_score(a, b):
    """Điểm gần đúng theo chuỗi và thứ tự từ; chỉ dùng làm gợi ý."""
    aa, bb = image_match_key(a), image_match_key(b)
    if not aa or not bb:
        return 0.0
    direct = SequenceMatcher(None, aa, bb).ratio()
    token = SequenceMatcher(None, " ".join(sorted(aa.split())),
                            " ".join(sorted(bb.split()))).ratio()
    return max(direct, token)

def add_image_entry(display_name, raw_bytes, archive_path=None):
    """Đọc ảnh từ bytes, lưu tên file gốc để ghép theo tên học viên."""
    try:
        pil = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
        image_entries.append({
            "id": f"img_{len(image_entries)}",
            "name": os.path.basename(str(display_name).replace("\\", "/")),
            "path": archive_path or display_name,
            "pil": pil.copy(),
            "key": image_match_key(os.path.basename(str(display_name).replace("\\", "/")))
        })
        return True
    except Exception:
        return False

if uploaded_files:
    seen_uploads = set()
    for uf in uploaded_files:
        filename = uf.name.lower()
        raw_upload = uf.getvalue()

        if filename.endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(raw_upload)) as z:
                    for zname in z.namelist():
                        if zname.lower().endswith((".jpg", ".jpeg", ".png", ".webp")) and not os.path.basename(zname).startswith("."):
                            try:
                                raw = z.read(zname)
                                display_name = os.path.basename(zname.replace("\\", "/"))
                                identity = (display_name.casefold(), len(raw), hash(raw[:2048]))
                                if identity in seen_uploads:
                                    continue
                                seen_uploads.add(identity)
                                if not add_image_entry(display_name, raw, zname):
                                    st.warning(f"Không đọc được ảnh trong ZIP: {zname}")
                            except Exception:
                                st.warning(f"Không đọc được ảnh trong ZIP: {zname}")
            except zipfile.BadZipFile:
                st.error(f"File ZIP bị lỗi: {uf.name}")

        elif filename.endswith(".rar"):
            try:
                # libarchive-c đọc được RAR5; cần khai báo libarchive-c trong requirements
                # và libarchive-dev trong packages.txt của Streamlit Cloud.
                import libarchive
                with tempfile.NamedTemporaryFile(suffix=".rar") as tmp_rar:
                    tmp_rar.write(raw_upload)
                    tmp_rar.flush()
                    with libarchive.file_reader(tmp_rar.name) as archive:
                        for entry in archive:
                            archive_name = str(entry.pathname).replace("\\", "/")
                            if not archive_name.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
                                continue
                            display_name = os.path.basename(archive_name)
                            try:
                                raw = b"".join(entry.get_blocks())
                                identity = (display_name.casefold(), len(raw), hash(raw[:2048]))
                                if identity in seen_uploads:
                                    continue
                                seen_uploads.add(identity)
                                if not add_image_entry(display_name, raw, archive_name):
                                    st.warning(f"Không đọc được ảnh trong RAR: {archive_name}")
                            except Exception:
                                st.warning(f"Không giải nén được ảnh trong RAR: {archive_name}")
            except ImportError:
                st.error(
                    "Ứng dụng chưa cài thư viện đọc RAR. Hãy thêm `libarchive-c` vào requirements.txt "
                    "và `libarchive-dev` vào packages.txt, sau đó khởi động lại ứng dụng."
                )
            except Exception as exc:
                st.error(f"Không đọc được file RAR {uf.name}: {exc}")

        elif filename.endswith((".jpg", ".jpeg", ".png", ".webp")):
            identity = (uf.name.casefold(), len(raw_upload), hash(raw_upload[:2048]))
            if identity not in seen_uploads:
                seen_uploads.add(identity)
                if not add_image_entry(uf.name, raw_upload):
                    st.warning(f"Không đọc được ảnh: {uf.name}")

if image_entries:
    st.info(f"📸 Đã đọc được **{len(image_entries)}** ảnh. Có thể tải trực tiếp ZIP/RAR; thứ tự ảnh không ảnh hưởng ghép tên.")
elif uploaded_files:
    st.error("Đã tải file nhưng chưa đọc được ảnh nào. Nếu là RAR, kiểm tra libarchive-c và libarchive-dev đã được cài; nếu là ZIP, kiểm tra file nén có ảnh JPG/PNG/WEBP bên trong.")

if not df_students.empty:
    st.divider()
    st.subheader("4️⃣ Đối chiếu ảnh với học viên – kiểm tra trước khi xuất thẻ")
    st.caption("Tự ghép tên chính xác; tự sửa lỗi gõ nhỏ khi các từ còn lại khớp. Trường hợp trùng tên hoặc khác biệt có thể đổi nghĩa sẽ được đưa ra xác nhận.")

    image_labels = {
        entry["id"]: f'{entry["name"]}  [{entry["path"]}]'
        for entry in image_entries
    }
    image_ids = [entry["id"] for entry in image_entries]
    entry_by_id = {entry["id"]: entry for entry in image_entries}

    # Tự ghép theo tên chính xác, sau đó chỉ tự sửa lỗi gõ rất nhỏ.
    # Không ghép mơ hồ khi có nhiều học viên/ảnh trùng tên.
    student_rows = list(df_students.reset_index(drop=True).iterrows())
    student_key_counts = {}
    for _, row in student_rows:
        k = image_match_key(str(row["Họ và tên"]))
        student_key_counts[k] = student_key_counts.get(k, 0) + 1

    images_by_key = {}
    for entry in image_entries:
        images_by_key.setdefault(entry["key"], []).append(entry)

    match_records = []
    claimed_image_ids = set()
    blocked_image_ids = set()

    # Lượt 1: ghép chính xác nếu chỉ có duy nhất một học viên và một ảnh cùng tên.
    for row_idx, row in student_rows:
        student_name = str(row["Họ và tên"])
        student_key = image_match_key(student_name)
        exact_images = images_by_key.get(student_key, []) if student_key else []

        rec = {
            "row_idx": row_idx,
            "name": student_name,
            "course": str(row.get("Hạng_Khóa", "")),
            "suggested_id": "",
            "score": 0.0,
            "match_type": "Chưa tìm thấy ảnh phù hợp"
        }

        if exact_images:
            if len(exact_images) == 1 and student_key_counts.get(student_key, 0) == 1:
                entry = exact_images[0]
                rec["suggested_id"] = entry["id"]
                rec["score"] = 1.0
                rec["match_type"] = "Tự ghép chính xác"
                claimed_image_ids.add(entry["id"])
            else:
                rec["score"] = 1.0
                rec["suggested_id"] = exact_images[0]["id"]
                rec["match_type"] = "Tên hoặc ảnh trùng – cần kiểm tra"
                blocked_image_ids.update(e["id"] for e in exact_images)

        match_records.append(rec)

    def safe_single_token_typo(student_name, photo_name):
        """Chỉ tự ghép nếu cùng số từ, mọi từ trùng trừ tối đa một lỗi gõ nhẹ."""
        a = image_match_key(student_name).split()
        b = image_match_key(photo_name).split()
        if len(a) != len(b) or len(a) < 2:
            return False
        token_scores = [SequenceMatcher(None, x, y).ratio() for x, y in zip(a, b)]
        exact_tokens = sum(x == y for x, y in zip(a, b))
        changed_scores = [score for x, y, score in zip(a, b, token_scores) if x != y]
        return (
            exact_tokens >= len(a) - 1
            and len(changed_scores) <= 1
            and (not changed_scores or changed_scores[0] >= 0.65)
        )

    # Lượt 2: tìm ứng viên gần giống. Chỉ tự ghép nếu một từ có lỗi gõ nhỏ,
    # các từ còn lại trùng hoàn toàn và ứng viên tốt nhất cách biệt rõ ràng.
    fuzzy_candidates = []
    for rec in match_records:
        if rec["suggested_id"] or "trùng" in rec["match_type"].lower():
            continue

        candidates = [
            e for e in image_entries
            if e["id"] not in claimed_image_ids and e["id"] not in blocked_image_ids
        ]
        scored = sorted(
            [(similarity_score(rec["name"], e["name"]), e) for e in candidates],
            key=lambda x: x[0], reverse=True
        )

        if not scored:
            continue

        best_score, best_entry = scored[0]
        second_score = scored[1][0] if len(scored) > 1 else 0.0
        rec["score"] = best_score

        if best_score >= 0.70:
            rec["suggested_id"] = best_entry["id"]
            rec["match_type"] = "Gợi ý gần giống – cần xác nhận"

        if (
            best_score >= 0.82
            and (best_score - second_score) >= 0.06
            and safe_single_token_typo(rec["name"], best_entry["name"])
        ):
            fuzzy_candidates.append((best_score, best_score - second_score, rec, best_entry))

    # Mỗi ảnh chỉ được tự gán cho một học viên.
    fuzzy_candidates.sort(key=lambda x: (x[0], x[1]), reverse=True)
    for score, margin, rec, entry in fuzzy_candidates:
        if entry["id"] in claimed_image_ids:
            rec["suggested_id"] = ""
            rec["match_type"] = "Ảnh ứng viên đã được gán cho người khác – cần kiểm tra"
            continue
        rec["suggested_id"] = entry["id"]
        rec["score"] = score
        rec["match_type"] = "Tự ghép gần đúng – lỗi gõ nhẹ"
        claimed_image_ids.add(entry["id"])

    suggestions = []
    for rec in match_records:
        row_idx = rec["row_idx"]
        student_key = image_match_key(rec["name"])
        state_key = f"photo_match_v4_{selected_sheet}_{row_idx}_{student_key}"
        if state_key not in st.session_state:
            st.session_state[state_key] = (
                rec["suggested_id"]
                if rec["match_type"].startswith("Tự ghép")
                else ""
            )
        suggestions.append({**rec, "state_key": state_key})

    exact_n = sum(x["match_type"] == "Tự ghép chính xác" for x in suggestions)
    near_n = sum("Gợi ý gần giống" in x["match_type"] or "ứng viên" in x["match_type"].lower() for x in suggestions)
    ambiguous_n = sum("trùng" in x["match_type"].lower() for x in suggestions)
    no_suggestion_n = sum("Chưa tìm thấy" in x["match_type"] for x in suggestions)

    st.write("**Tóm tắt nhận diện ban đầu**")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Tự ghép chính xác", exact_n)
    m2.metric("Cần xác nhận", near_n)
    m3.metric("Tên/ảnh trùng", ambiguous_n)
    m4.metric("Chưa tìm thấy", no_suggestion_n)

    if image_entries:
        with st.expander("📷 Xem danh sách ảnh đã tải lên", expanded=False):
            st.caption("Danh sách này giúp tìm ảnh đúng khi cần gán thủ công.")
            gallery_cols = st.columns(6)
            for idx, entry in enumerate(image_entries):
                with gallery_cols[idx % 6]:
                    st.image(entry["pil"], caption=entry["name"], use_container_width=True)

    st.markdown("### Bảng kiểm tra và gán ảnh")
    auto_assignable = [
        x for x in suggestions
        if x["match_type"].startswith("Tự ghép")
        and x["suggested_id"] in entry_by_id
    ]
    if auto_assignable:
        if st.button(
            f"⚡ ÁP DỤNG {len(auto_assignable)} ẢNH TỰ GHÉP AN TOÀN",
            type="primary",
            use_container_width=True,
            key=f"apply_auto_matches_v4_{selected_sheet}"
        ):
            for x in auto_assignable:
                st.session_state[x["state_key"]] = x["suggested_id"]
                widget_key = f"select_v4_{x['state_key']}"
                st.session_state[widget_key] = x["suggested_id"]
            st.success(f"Đã áp dụng {len(auto_assignable)} ảnh tự ghép. Kiểm tra các trường hợp trùng/gần giống trước khi tải thẻ.")
            st.rerun()
    st.caption("Ảnh có nhãn “Tự ghép chính xác” hoặc “Tự ghép gần đúng – lỗi gõ nhẹ” sẽ được tự gán. Ảnh trùng tên hoặc chỉ là gợi ý gần giống vẫn cần xác nhận để tránh nhầm người.")
    st.caption("Mỗi học viên có thể chọn ảnh khác bằng danh sách. Chọn “Chưa gán ảnh” nếu chưa xác định được; không nên đoán ảnh.")

    filter_choice = st.radio(
        "Lọc học viên cần kiểm tra",
        ["Tất cả", "Chỉ ảnh cần kiểm tra/chưa gán", "Chỉ ảnh đã tự ghép"],
        horizontal=True,
        key=f"match_filter_{selected_sheet}"
    )

    for item in suggestions:
        current_id = st.session_state.get(item["state_key"], "")
        if filter_choice == "Chỉ ảnh cần kiểm tra/chưa gán" and current_id and item["match_type"].startswith("Tự ghép"):
            continue
        if filter_choice == "Chỉ ảnh đã tự ghép" and not (current_id and item["match_type"].startswith("Tự ghép")):
            continue

        with st.container(border=True):
            left, right = st.columns([1, 3])
            with left:
                if current_id in entry_by_id:
                    st.image(entry_by_id[current_id]["pil"], use_container_width=True)
                elif item["suggested_id"] in entry_by_id:
                    st.image(entry_by_id[item["suggested_id"]]["pil"], caption="Ảnh gợi ý – chưa xác nhận", use_container_width=True)
                else:
                    st.caption("Chưa có ảnh")
            with right:
                st.markdown(f"**{item['row_idx'] + 1}. {item['name']}**")
                st.caption(f"Hạng/khóa trong Excel: {clean_course_label(item['course']) or 'Chưa có'}")
                st.caption(f"Nhận diện: {item['match_type']} · Độ tương đồng tên: {item['score']:.0%}")
                options = [""] + image_ids
                labels = {"": "— Chưa gán ảnh —", **image_labels}
                default_id = current_id if current_id in options else ""
                selected_id = st.selectbox(
                    "Chọn đúng file ảnh cho học viên này",
                    options=options,
                    index=options.index(default_id),
                    format_func=lambda x: labels.get(x, x),
                    key=f"select_v4_{item['state_key']}"
                )
                st.session_state[item["state_key"]] = selected_id
                if selected_id:
                    if not item["match_type"].startswith("Tự ghép") or selected_id != item["suggested_id"]:
                        st.success(f"Đã chọn: {entry_by_id[selected_id]['name']}")
                    else:
                        st.success(f"Đã tự ghép: {entry_by_id[selected_id]['name']}")
                else:
                    st.warning("Chưa gán ảnh – học viên này sẽ không có ảnh khi xuất nếu bật chế độ chỉ xuất người đã có ảnh.")

    # Tạo bộ dữ liệu thẻ từ lựa chọn đã được người dùng xác nhận.
    cards_data = []
    matched_count = 0
    used_image_ids = {}
    for item in suggestions:
        selected_id = st.session_state.get(item["state_key"], "")
        if selected_id and selected_id in entry_by_id:
            matched_count += 1
            used_image_ids.setdefault(selected_id, []).append(item["name"])
            entry = entry_by_id[selected_id]
            cropped_pil = auto_straighten_and_crop(
                entry["pil"],
                target_w_px=584,
                target_h_px=892,
                auto_trim_scan=auto_trim,
                face_center=face_center
            )
            cards_data.append({
                "name": item["name"],
                "course": item["course"],
                "file": entry["name"],
                "image": cropped_pil,
                "status": "✅ Đã ghép ảnh"
            })
        elif not only_matched:
            cards_data.append({
                "name": item["name"],
                "course": item["course"],
                "file": "—",
                "image": None,
                "status": "⚠️ Chưa gán ảnh"
            })

    duplicate_assignments = {img_id: names for img_id, names in used_image_ids.items() if len(names) > 1}
    if duplicate_assignments:
        st.error("⚠️ Có ảnh đang được gán cho nhiều học viên. Hãy kiểm tra trước khi in:")
        for img_id, names in duplicate_assignments.items():
            st.write(f"- **{entry_by_id[img_id]['name']}** đang gán cho: {', '.join(names)}")

    # Phát hiện học viên trùng tên trong Excel.
    duplicate_students = df_students["Họ và tên"].astype(str).map(image_match_key).duplicated(keep=False)
    if duplicate_students.any():
        dup_names = df_students.loc[duplicate_students, "Họ và tên"].astype(str).tolist()
        st.warning("Có học viên trùng họ tên trong Excel: " + "; ".join(dup_names) +
                   ". Cần kiểm tra thủ công để tránh nhầm người.")

    c_stat1, c_stat2, c_stat3 = st.columns(3)
    c_stat1.metric("Tổng học viên trong Excel", len(df_students))
    c_stat2.metric("Đã gán ảnh", matched_count)
    c_stat3.metric("Chưa gán ảnh", len(df_students) - matched_count)

    summary_df = pd.DataFrame([
        {
            "STT": idx + 1,
            "Họ và tên": c["name"],
            "Hạng/Khóa": clean_course_label(course_override) if course_override.strip() else clean_course_label(c["course"]),
            "File ảnh đã gán": c["file"],
            "Trạng thái": c["status"]
        }
        for idx, c in enumerate(cards_data)
    ])
    st.dataframe(summary_df, use_container_width=True, height=300)

    if duplicate_assignments:
        st.error("Không nên xuất thẻ khi một ảnh đang được gán cho nhiều học viên. Hãy sửa các lựa chọn phía trên.")
    elif cards_data:
        docx_bytes = build_cards_docx(cards_data, course_override=course_override)
        out_name = f"THE_HOC_VIEN_{(course_override or selected_sheet).replace(' ', '_')}.docx"
        st.download_button(
            label="📥 TẢI FILE WORD (.DOCX) ĐỂ IN THẺ NGAY",
            data=docx_bytes,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True,
            disabled=(matched_count == 0)
        )

