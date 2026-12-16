import io
import os
import re
import unicodedata
import zipfile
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


def infer_course_from_filename(filename: str) -> str:
    """Gợi ý hạng/khóa từ tên file; người dùng luôn có thể sửa trước khi in."""
    base = os.path.splitext(os.path.basename(filename or ""))[0].upper()
    patterns = [
        r"\b(CE|C1|B01|B0?1|B|C|D|A1)[\s._-]*K[\s._-]*(\d+)\b",
        r"\b(CE|C1|B01|B0?1|B|C|D|A1)[\s._-]*(\d+)\b",
    ]
    for pattern in patterns:
        m = re.search(pattern, base)
        if m:
            kind = m.group(1).replace(" ", "")
            number = m.group(2)
            return f"{kind}-K{number}" if kind in ("B", "B01") else f"{kind}-{number}"
    return ""


def find_header_row(df_raw: pd.DataFrame):
    """Tìm dòng tiêu đề có cột họ tên, tránh đọc nhầm tiêu đề lớn phía trên."""
    for idx, row in df_raw.iterrows():
        vals = [str(v).strip().lower() for v in row.values if pd.notna(v)]
        joined = " | ".join(vals)
        if any(k in joined for k in ("họ và tên", "họ tên", "họ tên học viên")):
            return idx
    return None


# ==========================================
# 2. XỬ LÝ ẢNH: TÌM 4 GÓC, NẮN PHỐI CẢNH, CĂN 2:3
# ==========================================
def order_points(pts):
    pts = np.asarray(pts, dtype=np.float32).reshape(4, 2)
    s = pts.sum(axis=1)
    d = np.diff(pts, axis=1).reshape(-1)
    return np.array([
        pts[np.argmin(s)], pts[np.argmin(d)],
        pts[np.argmax(s)], pts[np.argmax(d)]
    ], dtype=np.float32)


def warp_photo_quad(img, quad):
    """Nắn tấm ảnh theo 4 góc độc lập; trả None nếu hình học không hợp lệ."""
    rect = order_points(quad)
    tl, tr, br, bl = rect
    width_a = np.linalg.norm(br - bl)
    width_b = np.linalg.norm(tr - tl)
    height_a = np.linalg.norm(tr - br)
    height_b = np.linalg.norm(tl - bl)
    out_w = int(max(width_a, width_b))
    out_h = int(max(height_a, height_b))
    if out_w < 80 or out_h < 120 or out_h < out_w * 1.05:
        return None
    ratio = out_w / float(out_h)
    if not 0.48 <= ratio <= 1.05:
        return None
    dst = np.array([[0, 0], [out_w - 1, 0],
                    [out_w - 1, out_h - 1], [0, out_h - 1]], dtype=np.float32)
    matrix = cv2.getPerspectiveTransform(rect, dst)
    return cv2.warpPerspective(img, matrix, (out_w, out_h),
                               flags=cv2.INTER_CUBIC,
                               borderMode=cv2.BORDER_REPLICATE)


def detect_photo_quad(img):
    """Tìm viền ảnh kể cả khi nét mảnh/đứt; trả 4 góc theo thứ tự bất kỳ."""
    h, w = img.shape[:2]
    scale = min(1.0, 1400.0 / max(h, w))
    small = cv2.resize(img, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA) if scale < 1 else img.copy()
    sh, sw = small.shape[:2]
    gray = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)
    edges = cv2.Canny(blur, 10, 60)
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (7, 7))
    edges = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, kernel, iterations=3)
    contours, _ = cv2.findContours(edges, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
    image_area = float(sh * sw)
    candidates = []
    for c in contours:
        x, y, bw, bh = cv2.boundingRect(c)
        box_area = bw * bh
        ratio = bw / float(max(1, bh))
        if not (box_area > image_area * 0.24 and box_area < image_area * 0.97
                and 0.48 <= ratio <= 0.98 and cv2.contourArea(c) > image_area * 0.003):
            continue
        # Tứ giác thật được ưu tiên; nếu viền đứt, dùng hình chữ nhật xoay.
        peri = cv2.arcLength(c, True)
        approx = cv2.approxPolyDP(c, 0.025 * peri, True)
        if len(approx) == 4 and cv2.isContourConvex(approx):
            pts = approx.reshape(4, 2).astype(np.float32)
            quality = 1.0
        else:
            rect = cv2.minAreaRect(c)
            pts = cv2.boxPoints(rect).astype(np.float32)
            quality = 0.85
        candidates.append((box_area * quality, pts))
    if not candidates:
        return None
    candidates.sort(key=lambda x: x[0], reverse=True)
    return candidates[0][1] / scale


def rotate_small_skew(img):
    """Chỉ sửa nghiêng nhẹ khi không tìm được tứ giác; tránh tự xoay quá tay."""
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    edges = cv2.Canny(cv2.GaussianBlur(gray, (5, 5), 0), 40, 120)
    lines = cv2.HoughLinesP(edges, 1, np.pi / 1800, threshold=80,
                            minLineLength=max(60, img.shape[1] // 4), maxLineGap=20)
    angles = []
    if lines is not None:
        for line in lines[:, 0]:
            x1, y1, x2, y2 = line
            angle = np.degrees(np.arctan2(y2-y1, x2-x1))
            if abs(angle) <= 12:
                angles.append(angle)
    if not angles:
        return img
    angle = float(np.median(angles))
    if abs(angle) < 0.35 or abs(angle) > 8:
        return img
    h, w = img.shape[:2]
    M = cv2.getRotationMatrix2D((w/2, h/2), angle, 1.0)
    return cv2.warpAffine(img, M, (w, h), flags=cv2.INTER_CUBIC,
                          borderMode=cv2.BORDER_REPLICATE)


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


def crop_to_ratio(img, target_ratio, face_center=True):
    h, w = img.shape[:2]
    crop_w, crop_h = w, h
    if w / float(h) > target_ratio:
        crop_w = int(h * target_ratio)
    else:
        crop_h = int(w / target_ratio)
    cx, cy = w / 2.0, h / 2.0
    if face_center:
        cascade = load_face_cascade()
        if cascade is not None:
            gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
            faces = cascade.detectMultiScale(gray, scaleFactor=1.1, minNeighbors=5,
                                             minSize=(max(40, int(w*.08)), max(40, int(h*.08))))
            if len(faces):
                fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])
                cx = fx + fw / 2.0
                # Chừa khoảng trống phía trên đầu và lấy đủ vai.
                cy = fy + fh * 0.45 + crop_h * 0.12
    x1 = int(np.clip(cx - crop_w/2, 0, max(0, w-crop_w)))
    y1 = int(np.clip(cy - crop_h/2, 0, max(0, h-crop_h)))
    return img[y1:y1+crop_h, x1:x1+crop_w]


def auto_straighten_and_crop(pil_img: Image.Image, target_w_px=600, target_h_px=900,
                             auto_trim_scan=True, face_center=True):
    """Tự xử lý từng ảnh: 4 góc -> nắn phối cảnh -> crop 2:3; có fallback an toàn."""
    pil_img = ImageOps.exif_transpose(pil_img).convert("RGB")
    img = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)
    if auto_trim_scan:
        quad = detect_photo_quad(img)
        if quad is not None:
            warped = warp_photo_quad(img, quad)
            if warped is not None:
                img = warped
                # Bỏ viền giấy/khung scan rất mỏng, không cắt vào vai.
                wh, ww = img.shape[:2]
                inset_x, inset_y = int(ww * 0.012), int(wh * 0.012)
                if ww - 2*inset_x > 100 and wh - 2*inset_y > 150:
                    img = img[inset_y:wh-inset_y, inset_x:ww-inset_x]
        else:
            img = rotate_small_skew(img)
    ratio = target_w_px / float(target_h_px)
    cropped = crop_to_ratio(img, ratio, face_center=face_center)
    resized = cv2.resize(cropped, (target_w_px, target_h_px), interpolation=cv2.INTER_LANCZOS4)
    return Image.fromarray(cv2.cvtColor(resized, cv2.COLOR_BGR2RGB))


# ==========================================
# 3. ĐỌC FILE EXCEL LINH HOẠT
# ==========================================
def load_student_excel(uploaded_excel, sheet_name: str) -> pd.DataFrame:
    uploaded_excel.seek(0)
    df_raw = pd.read_excel(uploaded_excel, sheet_name=sheet_name, header=None)
    header_row = find_header_row(df_raw)
    if header_row is None:
        return pd.DataFrame(columns=["Họ và tên", "Hạng_Khóa"])
    uploaded_excel.seek(0)
    df = pd.read_excel(uploaded_excel, sheet_name=sheet_name, header=header_row)
    df.columns = [str(c).strip() for c in df.columns]

    name_col = next((c for c in df.columns
                     if any(k in c.lower() for k in ("họ tên", "họ và tên"))), None)
    if not name_col:
        return pd.DataFrame(columns=["Họ và tên", "Hạng_Khóa"])

    class_col = next((c for key in ("hạng đào tạo", "hạng", "khóa học", "khóa")
                      for c in df.columns if key in c.lower()), None)

    result = pd.DataFrame()
    result["Họ và tên"] = df[name_col].fillna("").astype(str).str.strip().str.upper()
    result = result[result["Họ và tên"].ne("") & result["Họ và tên"].str.lower().ne("nan")].copy()
    if class_col:
        result["Hạng_Khóa"] = df.loc[result.index, class_col].fillna("").astype(str).str.strip().apply(clean_course_label)
    else:
        result["Hạng_Khóa"] = ""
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
    txt_cell_w = 6.26
    card_w = img_cell_w + txt_cell_w
    gap_w = 0.80
    body_h = 4.60

    pic_w = 2.92
    pic_h = 4.38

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
            r1.bold = True

            p2 = c_head.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p2.paragraph_format.space_before = Pt(0)
            p2.paragraph_format.space_after = Pt(0)
            p2.paragraph_format.line_spacing = 1.05
            r2 = p2.add_run("NGUYỄN TRÌNH")
            r2.font.name = "Times New Roman"
            r2.font.size = Pt(10.5)
            r2.bold = True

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
st.caption("Tự động đọc danh sách Excel • Quét khớp tên ảnh • Xoay thẳng & Crop lọt lòng chuẩn khung Nguyễn Trình")

with st.sidebar:
    st.header("⚙️ Cấu hình xử lý")
    course_override = st.text_input(
        "Tên Hạng / Khóa in trên thẻ (để trống = lấy từ Excel)",
        value="",
        placeholder="Ví dụ: CE-18, B-K19 hoặc B01-K19"
    )
    auto_trim = st.checkbox("Tự tìm 4 góc và nắn ảnh xéo/phối cảnh", value=True)
    face_center = st.checkbox("Nhận diện khuôn mặt để căn ảnh 2:3", value=True)
    only_matched = st.checkbox("Chỉ xuất những học viên đã có ảnh", value=False)
    st.caption("Mỗi ảnh được nhận diện và chỉnh riêng; ảnh khó nhận diện cần kiểm tra ở phần xem trước.")

col1, col2 = st.columns(2)

with col1:
    st.subheader("1️⃣ Tải danh sách Excel")
    excel_file = st.file_uploader("Chọn file Excel (.xlsx, .xls)", type=["xlsx", "xls"])
    selected_sheet = None
    df_students = pd.DataFrame()

    if excel_file:
        inferred_course = infer_course_from_filename(excel_file.name)
        xls = pd.ExcelFile(excel_file)
        student_sheets = [s for s in xls.sheet_names
                          if not (("gv" in s.lower()) and any(k in s.lower() for k in ("xe", "th", "thuc_hanh")))]
        if not student_sheets:
            student_sheets = xls.sheet_names
        default_idx = 0
        for idx, sheet_name in enumerate(student_sheets):
            if sheet_name.lower() in ["danh_sach", "phan_cong_gv", "ce", "c1"]:
                default_idx = idx
                break
        selected_sheet = st.selectbox("Chọn Sheet danh sách học viên:", student_sheets, index=default_idx)
        if inferred_course:
            st.caption(f"Nhận diện gợi ý khóa từ tên file: **{inferred_course}** (có thể nhập đè ở thanh bên).")
        df_students = load_student_excel(excel_file, selected_sheet)
        st.success(f"Đã đọc được **{len(df_students)}** học viên từ sheet `{selected_sheet}`.")
        if len(df_students) and df_students["Hạng_Khóa"].fillna("").astype(str).str.strip().eq("").all() and not course_override.strip():
            st.warning("Excel chưa có cột hạng/khóa phù hợp. Hãy nhập chính xác hạng/khóa ở thanh bên trước khi xuất thẻ.")

with col2:
    st.subheader("2️⃣ Tải thư mục ảnh học viên")
    uploaded_files = st.file_uploader(
        "Chọn nhiều file ảnh (JPG, PNG, WEBP) hoặc 1 file ZIP nén thư mục ảnh",
        type=["jpg", "jpeg", "png", "webp", "zip"],
        accept_multiple_files=True
    )

image_dict_exact = {}
image_dict_no_accent = {}
duplicate_photo_names = []

if uploaded_files:
    for uf in uploaded_files:
        if uf.name.lower().endswith(".zip"):
            with zipfile.ZipFile(uf) as z:
                for zname in z.namelist():
                    if zname.lower().endswith((".jpg", ".jpeg", ".png", ".webp")) and not os.path.basename(zname).startswith("."):
                        base_name = os.path.basename(zname)
                        norm = normalize_name(base_name)
                        if norm in image_dict_exact:
                            duplicate_photo_names.append(base_name)
                        pil = Image.open(io.BytesIO(z.read(zname)))
                        image_dict_exact[norm] = (base_name, pil)
                        image_dict_no_accent[remove_accents(norm)] = (base_name, pil)
        else:
            norm = normalize_name(uf.name)
            if norm in image_dict_exact:
                duplicate_photo_names.append(uf.name)
            pil = Image.open(uf)
            image_dict_exact[norm] = (uf.name, pil)
            image_dict_no_accent[remove_accents(norm)] = (uf.name, pil)

    st.info(f"📸 Đã nạp **{len(image_dict_exact)}** ảnh học viên sẵn sàng ghép tự động.")
    if duplicate_photo_names:
        st.warning("Có tên file ảnh trùng nhau; hệ thống đang giữ file xuất hiện sau cùng. Hãy kiểm tra: " + ", ".join(duplicate_photo_names))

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
            raw_filename, raw_pil = matched_entry
            cropped_pil = auto_straighten_and_crop(
                raw_pil,
                target_w_px=584,
                target_h_px=892,
                auto_trim_scan=auto_trim,
                face_center=face_center
            )
            cards_data.append({
                "name": st_name,
                "course": st_course,
                "file": raw_filename,
                "image": cropped_pil,
                "status": "✅ Đã ghép"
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

    dup_names = df_students[df_students["Họ và tên"].duplicated(keep=False)]["Họ và tên"].tolist()
    if dup_names:
        st.warning("Danh sách có họ tên trùng nhau. Hãy kiểm tra CCCD/STT trong Excel trước khi in: " + ", ".join(sorted(set(dup_names))))
    missing_names = [c["name"] for c in cards_data if c["image"] is None]
    if missing_names:
        with st.expander(f"Xem {len(missing_names)} học viên chưa ghép được ảnh"):
            st.write("\n".join(f"- {n}" for n in missing_names))

    preview_items = [c for c in cards_data if c["image"] is not None][:6]
    if preview_items:
        st.write("**Xem trước ảnh sau khi tự động nắn thẳng & crop chuẩn khung thẻ:**")
        cols = st.columns(len(preview_items))
        for col, item in zip(cols, preview_items):
            with col:
                st.image(item["image"], caption=f"{item['name']}\n({clean_course_label(course_override) if course_override.strip() else clean_course_label(item['course'])})", use_container_width=True)

    if cards_data:
        docx_bytes = build_cards_docx(cards_data, course_override=course_override)
        out_name = f"THE_HOC_VIEN_{(course_override or selected_sheet).replace(' ', '_')}.docx"
        st.download_button(
            label="📥 TẢI FILE WORD (.DOCX) ĐỂ IN THẺ NGAY",
            data=docx_bytes,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True
        )

        photo_zip = io.BytesIO()
        with zipfile.ZipFile(photo_zip, "w", zipfile.ZIP_DEFLATED) as zf:
            for card in cards_data:
                if card["image"] is not None:
                    img_buf = io.BytesIO()
                    card["image"].save(img_buf, format="JPEG", quality=94)
                    safe_name = re.sub(r'[\\/:*?"<>|]+', "_", os.path.splitext(card["file"])[0]).strip()
                    zf.writestr(f"{safe_name}_2x3.jpg", img_buf.getvalue())
        photo_zip.seek(0)
        st.download_button(
            label="📦 TẢI ZIP ẢNH ĐÃ CHỈNH 2:3",
            data=photo_zip,
            file_name=f"ANH_HOC_VIEN_2x3_{(course_override or selected_sheet).replace(' ', '_')}.zip",
            mime="application/zip",
            use_container_width=True
        )
