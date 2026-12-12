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
    # Loại bỏ năm ở cuối dạng ".2026" và đổi dấu chấm thành gạch ngang
    s = re.sub(r"\.20\d{2}$", "", s)
    s = s.replace(".", "-").upper()
    # Nếu vô tình dính lịch học sau dấu cách như "CE-16 T2-T6", giữ phần hạng/khóa
    s = re.sub(r"\s+(T2|T3|T4|T5|T6|T7|CN).*$", "", s, flags=re.IGNORECASE).strip()
    return s

# ==========================================
# 2. TỰ ĐỘNG NẮN THẲNG & CROP CHUẨN KHUNG ẢNH THẺ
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
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        blur = cv2.GaussianBlur(gray, (5, 5), 0)
        mask = (blur < 242).astype(np.uint8) * 255
        kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (15, 15))
        mask = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, kernel)
        mask = cv2.morphologyEx(mask, cv2.MORPH_OPEN, kernel)

        contours, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        if contours:
            c = max(contours, key=cv2.contourArea)
            area_ratio = cv2.contourArea(c) / (w * h)
            if 0.20 < area_ratio < 0.96:
                rect = cv2.minAreaRect(c)
                angle = rect[2]
                if angle < -45:
                    angle += 90
                elif angle > 45:
                    angle -= 90

                if 0.2 < abs(angle) <= 12.0:
                    M = cv2.getRotationMatrix2D((w / 2, h / 2), angle, 1.0)
                    img = cv2.warpAffine(img, M, (w, h), flags=cv2.INTER_CUBIC, borderValue=(255, 255, 255))
                    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                    blur = cv2.GaussianBlur(gray, (5, 5), 0)
                    mask = (blur < 242).astype(np.uint8) * 255
                    mask = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, kernel)
                    contours, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
                    c = max(contours, key=cv2.contourArea)

                x, y, bw, bh = cv2.boundingRect(c)
                pad_x = int(bw * 0.025)
                pad_y = int(bh * 0.025)
                x1, y1 = max(0, x + pad_x), max(0, y + pad_y)
                x2, y2 = min(w, x + bw - pad_x), min(h, y + bh - pad_y)
                if (x2 - x1) > 60 and (y2 - y1) > 60:
                    img = img[y1:y2, x1:x2]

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

    # Ưu tiên cột hạng/khóa trước cột lịch học để tránh dính "T2-T6"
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
# 4. TẠO FILE WORD (DOCX) CỐ ĐỊNH KÍCH THƯỚC DỰA TRÊN DXA
# ==========================================
def cm_to_dxa(cm_val: float) -> int:
    return int(round(cm_val * 566.929))

def set_fixed_table_layout(table, col_widths_cm: list):
    tblPr = table._tbl.tblPr
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(sum(cm_to_dxa(w) for w in col_widths_cm)))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    # Cập nhật tblGrid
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

def build_cards_docx(cards_data: list, course_override: str = "") -> io.BytesIO:
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(0.75)
    sec.bottom_margin = Cm(0.75)
    sec.left_margin = Cm(0.8)
    sec.right_margin = Cm(0.8)

    # Tổng chiều rộng vùng in = 21.0 - 1.6 = 19.4 cm
    # 2 thẻ * 9.2 cm + khe giữa 1.0 cm = 19.4 cm
    card_w = 9.2
    gap_w = 1.0
    img_col_w = 3.06
    txt_col_w = card_w - img_col_w  # 6.14 cm

    outer_table = doc.add_table(rows=0, cols=3)
    outer_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    outer_table.autofit = False
    set_fixed_table_layout(outer_table, [card_w, gap_w, card_w])

    border_style = {"sz": 6, "val": "single", "color": "000000"}
    no_border = {"sz": 0, "val": "none", "color": "auto"}

    for i in range(0, len(cards_data), 2):
        r_head = outer_table.add_row()
        r_body = outer_table.add_row()
        prevent_row_split(r_head)
        prevent_row_split(r_body)

        r_head.height = Cm(1.1)
        r_body.height = Cm(4.62)

        set_cell_width_dxa(r_head.cells[1], gap_w)
        set_cell_width_dxa(r_body.cells[1], gap_w)
        set_cell_border(r_head.cells[1], top=no_border, bottom=no_border, left=no_border, right=no_border)
        set_cell_border(r_body.cells[1], top=no_border, bottom=no_border, left=no_border, right=no_border)

        for idx_in_pair, col_start in enumerate([0, 2]):
            item_idx = i + idx_in_pair
            c_head = r_head.cells[col_start]
            c_body = r_body.cells[col_start]
            set_cell_width_dxa(c_head, card_w)
            set_cell_width_dxa(c_body, card_w)

            if item_idx >= len(cards_data):
                set_cell_border(c_head, top=no_border, bottom=no_border, left=no_border, right=no_border)
                set_cell_border(c_body, top=no_border, bottom=no_border, left=no_border, right=no_border)
                continue

            student = cards_data[item_idx]
            full_name = student["name"]
            hang_text = clean_course_label(course_override) if course_override.strip() else clean_course_label(student["course"])

            # --- Ô TIÊU ĐỀ TRÊN ---
            set_cell_border(c_head, top=border_style, left=border_style, right=border_style, bottom=border_style)
            set_cell_margins(c_head, top=30, bottom=30, left=50, right=50)
            c_head.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p1 = c_head.paragraphs[0]
            p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p1.paragraph_format.space_before = Pt(0)
            p1.paragraph_format.space_after = Pt(1)
            run1 = p1.add_run("TRUNG TÂM GDNN VÀ SHLX")
            run1.font.name = "Times New Roman"
            run1.font.size = Pt(10)
            run1.bold = True

            p2 = c_head.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p2.paragraph_format.space_before = Pt(0)
            p2.paragraph_format.space_after = Pt(0)
            run2 = p2.add_run("NGUYỄN TRÌNH")
            run2.font.name = "Times New Roman"
            run2.font.size = Pt(10.5)
            run2.bold = True

            # --- Ô NỘI DUNG DƯỚI ---
            set_cell_border(c_body, top=border_style, left=border_style, right=border_style, bottom=border_style)
            set_cell_margins(c_body, top=0, bottom=0, left=0, right=0)

            inner = c_body.add_table(rows=1, cols=2)
            inner.autofit = False
            set_fixed_table_layout(inner, [img_col_w, txt_col_w])

            c_img = inner.rows[0].cells[0]
            c_txt = inner.rows[0].cells[1]
            set_cell_width_dxa(c_img, img_col_w)
            set_cell_width_dxa(c_txt, txt_col_w)
            inner.rows[0].height = Cm(4.60)

            set_cell_border(c_img, top=no_border, left=no_border, bottom=no_border, right=border_style)
            set_cell_border(c_txt, top=no_border, left=border_style, bottom=no_border, right=no_border)
            set_cell_margins(c_img, top=10, bottom=10, left=10, right=10)
            set_cell_margins(c_txt, top=50, bottom=50, left=60, right=60)

            c_img.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            c_txt.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p_img = c_img.paragraphs[0]
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(0)
            p_img.paragraph_format.space_after = Pt(0)
            if student["image"] is not None:
                img_buf = io.BytesIO()
                student["image"].save(img_buf, format="PNG")
                img_buf.seek(0)
                p_img.add_run().add_picture(img_buf, width=Cm(3.00), height=Cm(4.53))
            else:
                r_noimg = p_img.add_run("(Chưa có ảnh)")
                r_noimg.font.size = Pt(9)
                r_noimg.italic = True

            p_t1 = c_txt.paragraphs[0]
            p_t1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t1.paragraph_format.space_before = Pt(0)
            p_t1.paragraph_format.space_after = Pt(6)
            rt1 = p_t1.add_run("HỌC VIÊN TẬP LÁI XE")
            rt1.font.name = "Times New Roman"
            rt1.font.size = Pt(12.5)
            rt1.bold = True

            # Tự động điều chỉnh cỡ chữ theo độ dài tên để không tràn khung
            name_font_pt = 14.0 if len(full_name) <= 18 else (12.5 if len(full_name) <= 23 else 11.0)
            p_t2 = c_txt.add_paragraph()
            p_t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t2.paragraph_format.space_before = Pt(0)
            p_t2.paragraph_format.space_after = Pt(6)
            rt2 = p_t2.add_run(full_name)
            rt2.font.name = "Times New Roman"
            rt2.font.size = Pt(name_font_pt)
            rt2.bold = True
            rt2.font.color.rgb = RGBColor(0, 0, 0)

            hang_full = f"TẬP LÁI XE HẠNG: {hang_text}"
            hang_font_pt = 11.5 if len(hang_full) <= 24 else 10.0
            p_t3 = c_txt.add_paragraph()
            p_t3.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t3.paragraph_format.space_before = Pt(0)
            p_t3.paragraph_format.space_after = Pt(0)
            rt3 = p_t3.add_run(hang_full)
            rt3.font.name = "Times New Roman"
            rt3.font.size = Pt(hang_font_pt)
            rt3.bold = True

        r_space = outer_table.add_row()
        r_space.height = Cm(0.25)
        set_cell_width_dxa(r_space.cells[0], card_w)
        set_cell_width_dxa(r_space.cells[1], gap_w)
        set_cell_width_dxa(r_space.cells[2], card_w)
        for idx_c in range(3):
            set_cell_border(r_space.cells[idx_c], top=no_border, bottom=no_border, left=no_border, right=no_border)

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out

# ==========================================
# 5. GIAO DIỆN STREAMLIT
# ==========================================
st.title("🪪 TẠO THẺ HỌC VIÊN TẬP LÁI XE TỰ ĐỘNG")
st.caption("Tự động đọc danh sách Excel • Quét khớp tên ảnh • Nắn thẳng & Crop chuẩn khung thẻ Nguyễn Trình")

with st.sidebar:
    st.header("⚙️ Cấu hình xử lý")
    course_override = st.text_input(
        "Tên Hạng / Khóa in trên thẻ (Để trống = tự lấy từ Excel)",
        value="",
        placeholder="Ví dụ: CE-16 hoặc B01-K19"
    )
    auto_trim = st.checkbox("Tự động cắt viền trắng scan & nắn thẳng", value=True)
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
