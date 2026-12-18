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
    page_title="Tạo Thẻ Học Viên Tự Động - Nguyễn Trình (V5)",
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
        return "CE-16"
    s = re.sub(r"\.20\d{2}$", "", s)
    s = s.replace(".", "-").upper()
    s = re.sub(r"\s+(T2|T3|T4|T5|T6|T7|CN).*$", "", s, flags=re.IGNORECASE).strip()
    return s

# ==========================================
# 2. TỰ ĐỘNG XOAY THẲNG & CROP CHUẨN KHUNG ẢNH THẺ
# ==========================================
@st.cache_resource(show_spinner=False)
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
    """Detect the printed photo boundary on a thumbnail, then map coordinates back."""
    h, w = img.shape[:2]
    max_side = 1200
    scale = min(1.0, max_side / float(max(h, w)))
    if scale < 1.0:
        small = cv2.resize(img, (max(1, int(w * scale)), max(1, int(h * scale))),
                           interpolation=cv2.INTER_AREA)
    else:
        small = img

    sh, sw = small.shape[:2]
    gray = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (3, 3), 0)
    edges = cv2.Canny(blur, 45, 130)
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5))
    closed = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, kernel, iterations=1)

    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    best_rect = None
    best_area = 0
    for c in contours:
        x, y, bw, bh = cv2.boundingRect(c)
        area = bw * bh
        ratio = area / float(max(sw * sh, 1))
        aspect = bw / float(max(bh, 1))
        if 0.25 < ratio < 0.96 and 0.50 < aspect < 0.95 and area > best_area:
            best_area = area
            best_rect = (x, y, bw, bh)

    if best_rect is None:
        return None
    x, y, bw, bh = best_rect
    inv = 1.0 / scale
    x, y, bw, bh = [int(round(v * inv)) for v in (x, y, bw, bh)]
    x = max(0, min(x, w - 1))
    y = max(0, min(y, h - 1))
    bw = max(1, min(bw, w - x))
    bh = max(1, min(bh, h - y))
    # Rebuild a simple rectangle contour in original coordinates for minAreaRect.
    contour = np.array([[[x, y]], [[x + bw, y]], [[x + bw, y + bh]], [[x, y + bh]]],
                       dtype=np.int32)
    return (contour, (x, y, bw, bh))


def auto_straighten_and_crop(
    pil_img: Image.Image,
    target_w_px=608,
    target_h_px=920,
    auto_trim_scan=True,
    face_center=True
) -> Image.Image:
    """Process at bounded resolution to avoid memory spikes on large scans."""
    pil_img = pil_img.convert("RGB")
    pil_img.thumbnail((1800, 2400), Image.Resampling.LANCZOS)
    img = cv2.cvtColor(np.asarray(pil_img), cv2.COLOR_RGB2BGR)
    h, w = img.shape[:2]

    if auto_trim_scan:
        found = detect_inner_photo_rect(img)
        if found is not None:
            contour, (x, y, bw, bh) = found
            rect = cv2.minAreaRect(contour)
            (_, _), (rw, rh), angle = rect
            skew = angle if rw < rh else angle + 90
            if skew > 45:
                skew -= 90
            elif skew < -45:
                skew += 90

            # Only deskew a clearly tilted scan; leave upright portraits untouched.
            if 0.8 < abs(skew) <= 15.0:
                img = rotate_image_white_bg(img, skew)
                found = detect_inner_photo_rect(img)

            if found is not None:
                _, (x, y, bw, bh) = found
                # Small safety inset removes only the printed frame edge.
                pad_x = int(bw * 0.008)
                pad_y = int(bh * 0.008)
                x1, y1 = max(0, x + pad_x), max(0, y + pad_y)
                x2, y2 = min(w, x + bw - pad_x), min(h, y + bh - pad_y)
                if x2 - x1 > 80 and y2 - y1 > 80:
                    img = img[y1:y2, x1:x2]

    ch, cw = img.shape[:2]
    target_ratio = target_w_px / float(target_h_px)
    cropped = None

    if face_center:
        face_cascade = load_face_cascade()
        if face_cascade is not None:
            # Face detection runs on a smaller copy, never the full scan.
            max_face_side = 900
            face_scale = min(1.0, max_face_side / float(max(ch, cw)))
            if face_scale < 1.0:
                detect_img = cv2.resize(
                    img,
                    (max(1, int(cw * face_scale)), max(1, int(ch * face_scale))),
                    interpolation=cv2.INTER_AREA
                )
            else:
                detect_img = img
            f_gray = cv2.cvtColor(detect_img, cv2.COLOR_BGR2GRAY)
            faces = face_cascade.detectMultiScale(
                f_gray,
                scaleFactor=1.12,
                minNeighbors=5,
                minSize=(max(24, int(detect_img.shape[1] * 0.10)),
                         max(24, int(detect_img.shape[0] * 0.10)))
            )
            if len(faces) > 0:
                fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])
                inv = 1.0 / face_scale
                fx, fy, fw, fh = [int(round(v * inv)) for v in (fx, fy, fw, fh)]
                face_cx = fx + fw / 2.0
                face_cy = fy + fh * 0.45

                # Portrait framing: retain head, neck and shoulders without distorting.
                ideal_h = int(fh * 2.55)
                ideal_w = int(ideal_h * target_ratio)
                if ideal_w > cw or ideal_h > ch:
                    if cw / float(max(ch, 1)) > target_ratio:
                        crop_h = ch
                        crop_w = min(cw, int(crop_h * target_ratio))
                    else:
                        crop_w = cw
                        crop_h = min(ch, int(crop_w / target_ratio))
                else:
                    crop_w, crop_h = ideal_w, ideal_h

                x1 = int(np.clip(face_cx - crop_w / 2.0, 0, max(0, cw - crop_w)))
                # Put the face a little above center to leave natural shoulder space.
                y1 = int(np.clip(face_cy - crop_h * 0.34, 0, max(0, ch - crop_h)))
                cropped = img[y1:y1 + crop_h, x1:x1 + crop_w]

    if cropped is None or cropped.size == 0:
        if cw / float(max(ch, 1)) > target_ratio:
            crop_h = ch
            crop_w = max(1, int(crop_h * target_ratio))
            x1 = max(0, (cw - crop_w) // 2)
            cropped = img[:, x1:x1 + crop_w]
        else:
            crop_w = cw
            crop_h = max(1, int(crop_w / target_ratio))
            y1 = max(0, (ch - crop_h) // 2)
            cropped = img[y1:y1 + crop_h, :]

    resized = cv2.resize(cropped, (target_w_px, target_h_px), interpolation=cv2.INTER_AREA if cropped.shape[1] > target_w_px else cv2.INTER_CUBIC)
    return Image.fromarray(cv2.cvtColor(resized, cv2.COLOR_BGR2RGB))


@st.cache_data(show_spinner=False, max_entries=96)
def process_image_cached(image_bytes: bytes, auto_trim_scan: bool, face_center: bool) -> bytes:
    """Cache processed photo bytes so Streamlit reruns do not reprocess all photos."""
    with Image.open(io.BytesIO(image_bytes)) as im:
        result = auto_straighten_and_crop(
            im,
            target_w_px=608,
            target_h_px=920,
            auto_trim_scan=auto_trim_scan,
            face_center=face_center
        )
        buf = io.BytesIO()
        result.save(buf, format="JPEG", quality=92, optimize=True)
        return buf.getvalue()

# ==========================================
# 3. ĐỌC FILE EXCEL LINH HOẠT
# ==========================================
def load_student_excel(uploaded_excel, sheet_name: str) -> pd.DataFrame:
    df_raw = pd.read_excel(uploaded_excel, sheet_name=sheet_name, header=None)
    header_row = 0
    for idx, row in df_raw.iterrows():
        row_str = " ".join([str(v).lower() for v in row.values if pd.notna(v)])
        if "họ tên" in row_str or "họ và tên" in row_str:
            header_row = idx
            break

    df = pd.read_excel(uploaded_excel, sheet_name=sheet_name, header=header_row)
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

def set_min_row_height(row, height_cm: float):
    trPr = row._tr.get_or_add_trPr()
    for old in trPr.findall(qn("w:trHeight")):
        trPr.remove(old)
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(cm_to_dxa(height_cm)))
    trHeight.set(qn("w:hRule"), "atLeast")
    trPr.append(trHeight)


def set_exact_row_height(row, height_cm: float):
    trPr = row._tr.get_or_add_trPr()
    for old in trPr.findall(qn("w:trHeight")):
        trPr.remove(old)
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(cm_to_dxa(height_cm)))
    trHeight.set(qn("w:hRule"), "exact")
    trPr.append(trHeight)

def _set_paragraph_compact(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER):
    paragraph.alignment = alignment
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.keep_together = True
    paragraph.paragraph_format.widow_control = True


def _set_run_font(run, size_pt, bold=True):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)


def _remove_cell_default_paragraph(cell):
    # Bỏ đoạn trống mặc định để bảng con không bị đội chiều cao.
    if cell.paragraphs:
        p = cell.paragraphs[0]._element
        p.getparent().remove(p)


def _add_card_to_cell(container_cell, student, course_override,
                      img_cell_w, txt_cell_w, pic_w, pic_h,
                      body_h, b_solid, b_none):
    """Toàn bộ tiêu đề + ảnh + chữ nằm trong một khối thẻ duy nhất."""
    _remove_cell_default_paragraph(container_cell)

    # Vẽ cạnh trái trực tiếp trên ô của bảng bố cục ngoài.
    # Word đôi khi cắt nét trái của bảng lồng nhau khi bảng con sát mép ô cha.
    # Đặt nét trái ở ô cha giúp cạnh trái luôn hiển thị khi mở/in bằng Word.
    set_cell_border(container_cell, left=b_solid, top=b_none,
                    right=b_none, bottom=b_none)
    set_cell_margins(container_cell, top=0, bottom=0, left=0, right=0)

    # Một bảng vỏ chỉ có MỘT hàng/MỘT ô: Word không thể tách tiêu đề
    # khỏi thân thẻ khi hàng ngoài cũng được khóa cantSplit.
    shell = container_cell.add_table(rows=1, cols=1)
    shell.alignment = WD_TABLE_ALIGNMENT.CENTER
    shell.autofit = False
    shell_row = shell.rows[0]
    prevent_row_split(shell_row)
    shell_cell = shell_row.cells[0]
    set_cell_width_dxa(shell_cell, img_cell_w + txt_cell_w)
    # Cạnh trái do ô cha vẽ để tránh Word làm mất nét ở bảng lồng.
    set_cell_border(shell_cell, top=b_solid, left=b_none,
                    right=b_solid, bottom=b_solid)
    set_cell_margins(shell_cell, top=0, bottom=0, left=0, right=0)
    shell_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    p1 = shell_cell.paragraphs[0]
    _set_paragraph_compact(p1)
    p1.paragraph_format.line_spacing = 1.0
    p1.paragraph_format.space_before = Pt(2)
    _set_run_font(p1.add_run("TRUNG TÂM GDNN VÀ SHLX"), 10.5)

    p2 = shell_cell.add_paragraph()
    _set_paragraph_compact(p2)
    p2.paragraph_format.line_spacing = 1.0
    p2.paragraph_format.space_after = Pt(2)
    _set_run_font(p2.add_run("NGUYỄN TRÌNH"), 10.5)
    pPr = p2._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:color"), "000000")
    bottom.set(qn("w:space"), "2")
    pBdr.append(bottom)
    pPr.append(pBdr)

    # Bảng thân ảnh/chữ chỉ có một hàng, nằm bên trong ô vỏ của thẻ.
    body = shell_cell.add_table(rows=1, cols=2)
    body.alignment = WD_TABLE_ALIGNMENT.CENTER
    body.autofit = False
    set_fixed_table_layout(body, [img_cell_w, txt_cell_w])
    body_row = body.rows[0]
    prevent_row_split(body_row)
    set_exact_row_height(body_row, body_h)
    img_cell, txt_cell = body_row.cells
    set_cell_width_dxa(img_cell, img_cell_w)
    set_cell_width_dxa(txt_cell, txt_cell_w)
    set_cell_border(img_cell, left=b_none, right=b_solid, top=b_none, bottom=b_none)
    set_cell_border(txt_cell, left=b_none, right=b_none, top=b_none, bottom=b_none)
    set_cell_margins(img_cell, top=0, bottom=0, left=0, right=0)
    set_cell_margins(txt_cell, top=40, bottom=40, left=50, right=50)
    img_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    txt_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    p_img = img_cell.paragraphs[0]
    _set_paragraph_compact(p_img)
    p_img.paragraph_format.line_spacing = 1.0
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(0)
    p_img.paragraph_format.left_indent = Pt(0)
    p_img.paragraph_format.right_indent = Pt(0)
    if student.get("image") is not None:
        img_buf = io.BytesIO()
        student["image"].save(img_buf, format="PNG")
        img_buf.seek(0)
        p_img.add_run().add_picture(img_buf, width=Cm(pic_w), height=Cm(pic_h))
    else:
        r_noimg = p_img.add_run("(Chưa có ảnh)")
        r_noimg.font.name = "Times New Roman"
        r_noimg.font.size = Pt(9)
        r_noimg.italic = True

    full_name = str(student["name"])
    hang_text = (clean_course_label(course_override)
                 if course_override.strip()
                 else clean_course_label(student["course"]))
    p_t1 = txt_cell.paragraphs[0]
    _set_paragraph_compact(p_t1)
    p_t1.paragraph_format.space_after = Pt(8)
    p_t1.paragraph_format.line_spacing = 1.0
    _set_run_font(p_t1.add_run("HỌC VIÊN TẬP LÁI XE"), 13.5)

    name_font_pt = 15.0 if len(full_name) <= 17 else (13.0 if len(full_name) <= 22 else 11.5)
    p_t2 = txt_cell.add_paragraph()
    _set_paragraph_compact(p_t2)
    p_t2.paragraph_format.space_after = Pt(8)
    p_t2.paragraph_format.line_spacing = 1.0
    _set_run_font(p_t2.add_run(full_name), name_font_pt)

    hang_full = f"TẬP LÁI XE HẠNG: {hang_text}"
    hang_font_pt = 12.5 if len(hang_full) <= 23 else 11.0
    p_t3 = txt_cell.add_paragraph()
    _set_paragraph_compact(p_t3)
    p_t3.paragraph_format.line_spacing = 1.0
    _set_run_font(p_t3.add_run(hang_full), hang_font_pt)
    prevent_row_split(body_row)
    prevent_row_split(shell_row)

def build_cards_docx(cards_data: list, course_override: str = "") -> io.BytesIO:
    """
    Xuất Word theo từng trang, tối đa 8 thẻ/trang (2 cột x 4 hàng).
    Mỗi thẻ là một bảng con nằm trong một ô của bảng bố cục ngoài,
    đồng thời khóa hàng để Word không thể tách đầu thẻ và thân thẻ.
    """
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(0.75)
    sec.bottom_margin = Cm(0.75)
    sec.left_margin = Cm(0.8)
    sec.right_margin = Cm(0.8)
    sec.header_distance = Cm(0.3)
    sec.footer_distance = Cm(0.3)

    img_cell_w = 3.04
    txt_cell_w = 6.26
    card_w = img_cell_w + txt_cell_w
    gap_w = 0.80
    body_h = 4.60
    # Ảnh phủ kín toàn bộ ô ảnh; tỷ lệ crop được đồng bộ đúng với kích thước in.
    pic_w = 3.04
    pic_h = 4.60
    card_total_h = 1.15 + body_h

    b_solid = {"sz": 8, "val": "single", "color": "000000", "space": 0}
    b_none = {"sz": 0, "val": "none", "color": "auto", "space": 0}

    # Mỗi trang tối đa 8 học viên. Chủ động ngắt trang giữa các nhóm,
    # tránh để Word tự dồn một phần thẻ sang trang kế tiếp.
    page_size = 8
    pages = [cards_data[i:i + page_size] for i in range(0, len(cards_data), page_size)]

    for page_index, page_cards in enumerate(pages):
        if page_index > 0:
            doc.add_page_break()

        outer = doc.add_table(rows=0, cols=3)
        outer.alignment = WD_TABLE_ALIGNMENT.CENTER
        outer.autofit = False
        set_fixed_table_layout(outer, [card_w, gap_w, card_w])

        # Bảng ngoài không có viền; mỗi hàng chứa trọn hai thẻ.
        for row_index in range(4):
            row = outer.add_row()
            prevent_row_split(row)
            set_min_row_height(row, card_total_h)

            left_cell, gap_cell, right_cell = row.cells
            for cell, width in ((left_cell, card_w),
                                (gap_cell, gap_w),
                                (right_cell, card_w)):
                set_cell_width_dxa(cell, width)
                set_cell_border(cell, top=b_none, bottom=b_none,
                                left=b_none, right=b_none)
                set_cell_margins(cell, top=0, bottom=0, left=0, right=0)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            left_idx = row_index * 2
            right_idx = left_idx + 1

            if left_idx < len(page_cards):
                _add_card_to_cell(
                    left_cell, page_cards[left_idx], course_override,
                    img_cell_w, txt_cell_w, pic_w, pic_h,
                    body_h, b_solid, b_none
                )
            if right_idx < len(page_cards):
                _add_card_to_cell(
                    right_cell, page_cards[right_idx], course_override,
                    img_cell_w, txt_cell_w, pic_w, pic_h,
                    body_h, b_solid, b_none
                )

            # Khoảng cách dọc giữa các hàng thẻ, không tạo đường viền.
            if row_index < 3:
                gap_row = outer.add_row()
                prevent_row_split(gap_row)
                set_exact_row_height(gap_row, 0.28)
                for cell, width in zip(gap_row.cells, [card_w, gap_w, card_w]):
                    set_cell_width_dxa(cell, width)
                    set_cell_border(cell, top=b_none, bottom=b_none,
                                    left=b_none, right=b_none)
                    set_cell_margins(cell, top=0, bottom=0, left=0, right=0)

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out

# ==========================================
# 5. GIAO DIỆN STREAMLIT
# ==========================================
st.title("🪪 TẠO THẺ HỌC VIÊN TẬP LÁI XE TỰ ĐỘNG")
st.caption("Tự động đọc danh sách Excel • Quét khớp tên ảnh • Crop ảnh ngay; chỉ xoay/nắn khi phát hiện ảnh nghiêng")

with st.sidebar:
    st.header("⚙️ Cấu hình xử lý")
    course_override = st.text_input(
        "Tên Hạng / Khóa in trên thẻ (Để trống = tự lấy từ Excel)",
        value="",
        placeholder="Ví dụ: CE-16 hoặc B01-K19"
    )
    auto_trim = st.checkbox("Tự động crop viền; chỉ xoay/nắn khi ảnh bị nghiêng", value=True)
    face_center = st.checkbox("Tự động nhận diện khuôn mặt để căn chuẩn", value=True)
    only_matched = st.checkbox("Chỉ xuất những học viên đã có ảnh", value=False)

col1, col2 = st.columns(2)

with col1:
    st.subheader("1️⃣ Tải danh sách Excel")
    excel_file = st.file_uploader("Chọn file Excel (.xlsx, .xls)", type=["xlsx", "xls"])
    selected_sheet = None
    df_students = pd.DataFrame()

    if excel_file:
        xls = pd.ExcelFile(excel_file)
        default_idx = 0
        for idx, s in enumerate(xls.sheet_names):
            if s.lower() in ["danh_sach", "phan_cong_gv"]:
                default_idx = idx
                break
        selected_sheet = st.selectbox("Chọn Sheet danh sách:", xls.sheet_names, index=default_idx)
        df_students = load_student_excel(excel_file, selected_sheet)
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
    MAX_IMAGE_FILES = 400
    MAX_SINGLE_IMAGE_BYTES = 20 * 1024 * 1024
    MAX_TOTAL_IMAGE_BYTES = 250 * 1024 * 1024
    loaded_count = 0
    total_bytes = 0
    skipped_files = []

    def add_image_bytes(base_name: str, data: bytes):
        nonlocal_dummy = None
        norm = normalize_name(base_name)
        image_dict_exact[norm] = (base_name, data)
        image_dict_no_accent[remove_accents(norm)] = (base_name, data)

    for uf in uploaded_files:
        if uf.name.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(uf) as z:
                    for info in z.infolist():
                        if info.is_dir():
                            continue
                        zname = info.filename
                        if not zname.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
                            continue
                        base_name = os.path.basename(zname)
                        if not base_name or base_name.startswith(".") or "__MACOSX" in zname:
                            continue
                        if loaded_count >= MAX_IMAGE_FILES:
                            skipped_files.append("Đã chạm giới hạn 400 ảnh")
                            break
                        if info.file_size > MAX_SINGLE_IMAGE_BYTES or total_bytes + info.file_size > MAX_TOTAL_IMAGE_BYTES:
                            skipped_files.append(f"{base_name}: vượt giới hạn dung lượng")
                            continue
                        data = z.read(info)
                        # Verify image header safely; defer full processing until matched.
                        try:
                            with Image.open(io.BytesIO(data)) as test_im:
                                test_im.verify()
                        except Exception:
                            skipped_files.append(f"{base_name}: file ảnh lỗi")
                            continue
                        add_image_bytes(base_name, data)
                        loaded_count += 1
                        total_bytes += len(data)
            except zipfile.BadZipFile:
                skipped_files.append(f"{uf.name}: ZIP không hợp lệ")
        else:
            if loaded_count >= MAX_IMAGE_FILES:
                skipped_files.append("Đã chạm giới hạn 400 ảnh")
                continue
            data = uf.getvalue()
            if len(data) > MAX_SINGLE_IMAGE_BYTES or total_bytes + len(data) > MAX_TOTAL_IMAGE_BYTES:
                skipped_files.append(f"{uf.name}: vượt giới hạn dung lượng")
                continue
            try:
                with Image.open(io.BytesIO(data)) as test_im:
                    test_im.verify()
            except Exception:
                skipped_files.append(f"{uf.name}: file ảnh lỗi")
                continue
            add_image_bytes(uf.name, data)
            loaded_count += 1
            total_bytes += len(data)

    st.info(f"📸 Đã nạp **{len(image_dict_exact)}** ảnh học viên sẵn sàng ghép tự động.")
    if skipped_files:
        st.warning("Một số ảnh đã bỏ qua để tránh treo ứng dụng: " + "; ".join(skipped_files[:8]))

if not df_students.empty:
    st.divider()
    st.subheader("3️⃣ Kiểm tra ghép ảnh & Xuất file Word in thẻ")

    cards_data = []
    matched_count = 0
    progress = st.progress(0, text="Đang ghép ảnh học viên...")
    total_students = max(1, len(df_students))
    error_rows = []

    for pos, (_, row) in enumerate(df_students.iterrows(), start=1):
        st_name = row["Họ và tên"]
        st_course = row["Hạng_Khóa"]
        norm_st = normalize_name(st_name)

        matched_entry = image_dict_exact.get(norm_st) or image_dict_no_accent.get(remove_accents(norm_st))
        if matched_entry:
            raw_filename, raw_bytes = matched_entry
            try:
                processed_bytes = process_image_cached(raw_bytes, auto_trim, face_center)
                cropped_pil = Image.open(io.BytesIO(processed_bytes)).copy()
                matched_count += 1
                cards_data.append({
                    "name": st_name,
                    "course": st_course,
                    "file": raw_filename,
                    "image": cropped_pil,
                    "status": "✅ Đã ghép"
                })
            except Exception as exc:
                error_rows.append(f"{st_name}: {type(exc).__name__}")
                cards_data.append({
                    "name": st_name,
                    "course": st_course,
                    "file": raw_filename,
                    "image": None,
                    "status": "⚠️ Lỗi xử lý ảnh"
                })
        else:
            if not only_matched:
                cards_data.append({
                    "name": st_name,
                    "course": st_course,
                    "file": "—",
                    "image": None,
                    "status": "⚠️ Thiếu ảnh"
                })
        progress.progress(pos / total_students, text=f"Đang xử lý {pos}/{len(df_students)} học viên...")
    progress.empty()
    if error_rows:
        st.warning("Không xử lý được một số ảnh, ứng dụng vẫn tiếp tục: " + "; ".join(error_rows[:10]))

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
            "Trạng thái": c["status"]
        }
        for idx, c in enumerate(cards_data)
    ])
    st.dataframe(summary_df, use_container_width=True, height=250)

    preview_items = [c for c in cards_data if c["image"] is not None][:6]
    if preview_items:
        st.write("**Xem trước ảnh sau khi crop; ảnh nghiêng mới được tự động nắn thẳng:**")
        cols = st.columns(len(preview_items))
        for col, item in zip(cols, preview_items):
            with col:
                st.image(item["image"], caption=f"{item['name']}\n({clean_course_label(course_override) if course_override.strip() else clean_course_label(item['course'])})", use_container_width=True)

    if cards_data:
        try:
            docx_bytes = build_cards_docx(cards_data, course_override=course_override)
        except Exception as exc:
            st.error(f"Không tạo được file Word: {type(exc).__name__}: {exc}")
            st.stop()
        out_name = f"THE_HOC_VIEN_{(course_override or selected_sheet).replace(' ', '_')}.docx"
        st.download_button(
            label="📥 TẢI FILE WORD (.DOCX) ĐỂ IN THẺ NGAY",
            data=docx_bytes,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True
        )
