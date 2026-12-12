import io
import os
import re
import unicodedata
import zipfile
import cv2
import numpy as np
import pandas as pd
import streamlit as stimport io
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
    """Tìm khung ảnh thẻ thật bên trong trang scan (bỏ qua viền trắng máy scan)."""
    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)

    # Bắt biên cạnh sắc nét của ảnh thẻ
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
        # Ảnh thẻ thường có tỷ lệ ngang/dọc khoảng 0.55 - 0.85 và chiếm 25% - 92% khung scan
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

    # Bước 1: Xoay thẳng và cắt bỏ khung viền trắng máy scan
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

            # Gọt lấn vào trong 4% để loại sạch đường viền xám/trắng của tấm ảnh scan
            pad_x = int(bw * 0.04)
            pad_y = int(bh * 0.04)
            x1 = max(0, x + pad_x)
            y1 = max(0, y + pad_y)
            x2 = min(w, x + bw - pad_x)
            y2 = min(h, y + bh - pad_y)
            if (x2 - x1) > 60 and (y2 - y1) > 60:
                img = img[y1:y2, x1:x2]

    # Bước 2: Crop chuẩn tỷ lệ ảnh thẻ dựa theo khuôn mặt (đảm bảo không còn viền trắng xung quanh)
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

                # Chiều cao khung ảnh thẻ chuẩn gấp ~2.35 lần chiều cao khuôn mặt (từ trán xuống cằm)
                ideal_h = int(fh * 2.38)
                ideal_w = int(ideal_h * target_ratio)

                # Giới hạn không vượt quá kích thước ảnh hiện có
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

def set_exact_row_height(row, height_cm: float):
    trPr = row._tr.get_or_add_trPr()
    for old in trPr.findall(qn("w:trHeight")):
        trPr.remove(old)
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(cm_to_dxa(height_cm)))
    trHeight.set(qn("w:hRule"), "exact")
    trPr.append(trHeight)

def build_cards_docx(cards_data: list, course_override: str = "") -> io.BytesIO:
    """
    Khung thẻ cố định chuẩn:
    - Ô ảnh: 3.04 x 4.60 cm, ảnh lọt lòng bên trong: 2.92 x 4.46 cm (không bao giờ đè mất nét kẻ viền)
    - 8 thẻ / trang A4 (2 cột x 4 hàng)
    """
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
    card_w = img_cell_w + txt_cell_w  # 9.30 cm
    gap_w = 0.80
    body_h = 4.60

    # Ảnh chèn nhỏ hơn ô 1.2mm (0.12cm) để lộ trọn vẹn 4 đường viền đen của ô
    pic_w = 2.92
    pic_h = 4.46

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

        # Khe giữa (cột 2)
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

            # --- KHUNG TIÊU ĐỀ TRÊN ---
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

            # --- Ô ẢNH TRÁI (LỌT LÒNG TRONG KHUNG, GIỮ NGUYÊN 4 ĐƯỜNG KẺ ĐEN) ---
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

            # --- Ô THÔNG TIN PHẢI ---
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

        # Hàng đệm trắng ngăn cách giữa 2 hàng thẻ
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
        "Tên Hạng / Khóa in trên thẻ (Để trống = tự lấy từ Excel)",
        value="",
        placeholder="Ví dụ: CE-16 hoặc B01-K19"
    )
    auto_trim = st.checkbox("Tự động cắt viền scan & xoay thẳng ảnh xéo", value=True)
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
    for uf in uploaded_files:
        if uf.name.lower().endswith(".zip"):
            with zipfile.ZipFile(uf) as z:
                for zname in z.namelist():
                    if zname.lower().endswith((".jpg", ".jpeg", ".png", ".webp")) and not os.path.basename(zname).startswith("."):
                        base_name = os.path.basename(zname)
                        norm = normalize_name(base_name)
                        pil = Image.open(io.BytesIO(z.read(zname)))
                        image_dict_exact[norm] = (base_name, pil)
                        image_dict_no_accent[remove_accents(norm)] = (base_name, pil)
        else:
            norm = normalize_name(uf.name)
            pil = Image.open(uf)
            image_dict_exact[norm] = (uf.name, pil)
            image_dict_no_accent[remove_accents(norm)] = (uf.name, pil)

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
# 2. TỰ ĐỘNG NẮN THẲNG ẢNH XÉO & CROP CHUẨN KHUNG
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

def detect_card_contour(img: np.ndarray):
    """Phát hiện khung chữ nhật của ảnh thẻ đặt trên bàn scan (kể cả khi nền ảnh màu trắng)."""
    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)

    # Kết hợp ngưỡng độ sáng (bắt viền bóng/xám mờ < 246) + biên Canny (bắt cạnh viền ảnh trắng)
    mask_thresh = (blur < 246).astype(np.uint8) * 255
    edges = cv2.Canny(blur, 25, 90)
    edges_dilated = cv2.dilate(edges, cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5)), iterations=2)

    combined = cv2.bitwise_or(mask_thresh, edges_dilated)
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (19, 19))
    closed = cv2.morphologyEx(combined, cv2.MORPH_CLOSE, kernel)

    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    best_c = None
    best_area = 0
    for c in contours:
        area = cv2.contourArea(c)
        ratio = area / float(w * h)
        if 0.22 < ratio < 0.96 and area > best_area:
            best_area = area
            best_c = c
    return best_c

def auto_straighten_and_crop(
    pil_img: Image.Image,
    target_w_px=608,
    target_h_px=918,
    auto_trim_scan=True,
    face_center=True
) -> Image.Image:
    img = cv2.cvtColor(np.array(pil_img.convert("RGB")), cv2.COLOR_RGB2BGR)
    h, w = img.shape[:2]

    if auto_trim_scan:
        c = detect_card_contour(img)
        if c is not None:
            rect = cv2.minAreaRect(c)
            (rcx, rcy), (rw, rh), angle = rect
            # Chuẩn hóa góc lệch về khoảng [-45, 45]
            if rw < rh:
                skew = angle
            else:
                skew = angle + 90
            if skew > 45:
                skew -= 90
            elif skew < -45:
                skew += 90

            # Xoay thẳng nếu ảnh đặt xéo trên máy scan (từ 0.3 độ đến 25 độ)
            if 0.3 <= abs(skew) <= 25.0:
                img = rotate_image_white_bg(img, skew)
                c2 = detect_card_contour(img)
                if c2 is not None:
                    c = c2

            x, y, bw, bh = cv2.boundingRect(c)
            # Cắt lấn vào trong 3.5% để loại bỏ hoàn toàn viền xám/trắng bao quanh ảnh thẻ
            pad_x = int(bw * 0.035)
            pad_y = int(bh * 0.035)
            x1 = max(0, x + pad_x)
            y1 = max(0, y + pad_y)
            x2 = min(w, x + bw - pad_x)
            y2 = min(h, y + bh - pad_y)
            if (x2 - x1) > 60 and (y2 - y1) > 60:
                img = img[y1:y2, x1:x2]

    # Crop đúng tỷ lệ khung thẻ (3.04 / 4.59) và căn khuôn mặt vào giữa
    ch, cw = img.shape[:2]
    target_ratio = target_w_px / target_h_px
    cropped = None

    if face_center:
        face_cascade = load_face_cascade()
        if face_cascade is not None:
            f_gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
            faces = face_cascade.detectMultiScale(
                f_gray, scaleFactor=1.1, minNeighbors=5, minSize=(int(cw * 0.15), int(ch * 0.15))
            )
            if len(faces) > 0:
                fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])
                cx = fx + fw / 2.0
                cy = fy + fh * 0.45

                if cw / ch > target_ratio:
                    crop_h = ch
                    crop_w = int(crop_h * target_ratio)
                    x1 = int(np.clip(cx - crop_w / 2.0, 0, cw - crop_w))
                    y1 = 0
                else:
                    crop_w = cw
                    crop_h = int(crop_w / target_ratio)
                    x1 = 0
                    y1 = int(np.clip(cy - crop_h * 0.43, 0, ch - crop_h))

                cropped = img[y1:y1 + crop_h, x1:x1 + crop_w]

    if cropped is None:
        if cw / ch > target_ratio:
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
# 4. TẠO FILE WORD CHUẨN KHUNG GỐC (KHÍT ẢNH, LIỀN ĐƯỜNG KẺ)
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

    # Xóa cell margin mặc định của toàn bảng để ảnh sát khung tuyệt đối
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
    tcBorders = tcPr.first_child_found_in("w:tcBorders")
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for edge in ("top", "left", "bottom", "right"):
        edge_data = kwargs.get(edge)
        if edge_data:
            tag = f"w:{edge}"
            element = tcBorders.find(qn(tag))
            if element is None:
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
    """
    Bố cục bảng 5 cột trực tiếp (không lồng bảng):
    [Cột 0: Ảnh trái 3.04cm] [Cột 1: Chữ trái 6.26cm] [Cột 2: Khe giữa 0.8cm] [Cột 3: Ảnh phải 3.04cm] [Cột 4: Chữ phải 6.26cm]
    Tổng chiều rộng = 9.30 + 0.80 + 9.30 = 19.40 cm (vừa khít trang A4 lề 0.8cm).
    """
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(0.75)
    sec.bottom_margin = Cm(0.75)
    sec.left_margin = Cm(0.8)
    sec.right_margin = Cm(0.8)

    img_w = 3.04
    txt_w = 6.26
    card_w = img_w + txt_w  # 9.30 cm
    gap_w = 0.80
    img_h = 4.58

    table = doc.add_table(rows=0, cols=5)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_fixed_table_layout(table, [img_w, txt_w, gap_w, img_w, txt_w])

    b_solid = {"sz": 6, "val": "single", "color": "000000", "space": 0}
    b_none = {"sz": 0, "val": "none", "color": "auto", "space": 0}

    for i in range(0, len(cards_data), 2):
        r_head = table.add_row()
        r_body = table.add_row()
        prevent_row_split(r_head)
        prevent_row_split(r_body)
        set_exact_row_height(r_head, 1.15)
        set_exact_row_height(r_body, img_h)

        # Khe giữa (cột 2) không có viền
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
                set_cell_width_dxa(c_h_left, img_w)
                set_cell_width_dxa(c_h_right, txt_w)
                set_cell_width_dxa(c_img, img_w)
                set_cell_width_dxa(c_txt, txt_w)
                for c_empty in (c_h_left, c_h_right, c_img, c_txt):
                    set_cell_border(c_empty, top=b_none, bottom=b_none, left=b_none, right=b_none)
                continue

            # Gộp 2 ô hàng tiêu đề thành 1 ô rộng 9.30 cm
            c_head = c_h_left.merge(c_h_right)
            set_cell_width_dxa(c_head, card_w)
            set_cell_width_dxa(c_img, img_w)
            set_cell_width_dxa(c_txt, txt_w)

            student = cards_data[item_idx]
            full_name = student["name"]
            hang_text = clean_course_label(course_override) if course_override.strip() else clean_course_label(student["course"])

            # --- KHUNG TIÊU ĐỀ TRÊN ---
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

            # --- Ô ẢNH TRÁI (KHÍT SÁT KHUNG 100%, KHÔNG MARGIN) ---
            set_cell_border(c_img, top=b_solid, left=b_solid, bottom=b_solid, right=b_solid)
            set_cell_margins(c_img, top=0, bottom=0, left=0, right=0)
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
                p_img.add_run().add_picture(img_buf, width=Cm(img_w), height=Cm(img_h))
            else:
                r_noimg = p_img.add_run("(Chưa có ảnh)")
                r_noimg.font.size = Pt(9)
                r_noimg.italic = True

            # --- Ô THÔNG TIN PHẢI ---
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

        # Hàng đệm trắng ngăn cách giữa 2 hàng thẻ
        r_gap = table.add_row()
        set_exact_row_height(r_gap, 0.28)
        for col_i, w_val in enumerate([img_w, txt_w, gap_w, img_w, txt_w]):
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
st.caption("Tự động đọc danh sách Excel • Quét khớp tên ảnh • Nắn thẳng ảnh xéo & Crop khít khung Nguyễn Trình")

with st.sidebar:
    st.header("⚙️ Cấu hình xử lý")
    course_override = st.text_input(
        "Tên Hạng / Khóa in trên thẻ (Để trống = tự lấy từ Excel)",
        value="",
        placeholder="Ví dụ: CE-16 hoặc B01-K19"
    )
    auto_trim = st.checkbox("Tự động cắt viền scan & xoay thẳng ảnh xéo", value=True)
    face_center = st.checkbox("Tự động nhận diện khuôn mặt để căn giữa", value=True)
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
    for uf in uploaded_files:
        if uf.name.lower().endswith(".zip"):
            with zipfile.ZipFile(uf) as z:
                for zname in z.namelist():
                    if zname.lower().endswith((".jpg", ".jpeg", ".png", ".webp")) and not os.path.basename(zname).startswith("."):
                        base_name = os.path.basename(zname)
                        norm = normalize_name(base_name)
                        pil = Image.open(io.BytesIO(z.read(zname)))
                        image_dict_exact[norm] = (base_name, pil)
                        image_dict_no_accent[remove_accents(norm)] = (base_name, pil)
        else:
            norm = normalize_name(uf.name)
            pil = Image.open(uf)
            image_dict_exact[norm] = (uf.name, pil)
            image_dict_no_accent[remove_accents(norm)] = (uf.name, pil)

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
            raw_filename, raw_pil = matched_entry
            cropped_pil = auto_straighten_and_crop(
                raw_pil,
                target_w_px=608,
                target_h_px=918,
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
