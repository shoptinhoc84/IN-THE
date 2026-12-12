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
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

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
    # Bỏ phần mở rộng nếu là tên file
    text = os.path.splitext(str(text))[0]
    # Bỏ số thứ tự, dấu gạch ngang, gạch dưới ở đầu (vd: "1 NGUYỄN TUẤN ANH" -> "NGUYỄN TUẤN ANH")
    text = re.sub(r"^[\d\s\.\-\_]+", "", text)
    # Chuẩn hóa Unicode NFC và viết hoa gọn khoảng trắng
    text = unicodedata.normalize("NFC", text).strip().upper()
    text = re.sub(r"\s+", " ", text)
    return text

def remove_accents(text: str) -> str:
    text = text.replace("Đ", "D").replace("đ", "d")
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join([c for c in nfkd if not unicodedata.combining(c)]).upper()

# ==========================================
# 2. TỰ ĐỘNG NẮN THẲNG & CROP CHUẨN KHUNG ẢNH THẺ
# ==========================================
def auto_straighten_and_crop(pil_img: Image.Image, target_w_px=608, target_h_px=918, auto_trim_scan=True, face_center=True) -> Image.Image:
    """
    Xử lý ảnh đầu vào kích thước bất kỳ:
    - Bỏ viền trắng máy scan + nắn thẳng độ nghiêng
    - Căn khuôn mặt vào giữa theo chuẩn ảnh thẻ (tỷ lệ 3.04 x 4.59 cm)
    """
    img = cv2.cvtColor(np.array(pil_img.convert("RGB")), cv2.COLOR_RGB2BGR)
    h, w = img.shape[:2]

    # Bước 1: Cắt bỏ viền trắng scan & nắn thẳng nếu ảnh có nền trắng bao quanh
    if auto_trim_scan:
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        blur = cv2.GaussianBlur(gray, (5, 5), 0)
        # Vùng ảnh thẻ thật tối hơn nền trắng máy scan (< 242)
        mask = (blur < 242).astype(np.uint8) * 255
        kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (15, 15))
        mask = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, kernel)
        mask = cv2.morphologyEx(mask, cv2.MORPH_OPEN, kernel)

        contours, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        if contours:
            c = max(contours, key=cv2.contourArea)
            area_ratio = cv2.contourArea(c) / (w * h)
            # Nếu vùng ảnh nằm gọn trong trang scan (chiếm 20% - 96% diện tích)
            if 0.20 < area_ratio < 0.96:
                rect = cv2.minAreaRect(c)
                angle = rect[2]
                if angle < -45:
                    angle += 90
                elif angle > 45:
                    angle -= 90

                # Xoay thẳng nếu bị nghiêng nhẹ (-12 đến 12 độ)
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
                # Gọt nhẹ 2.5% viền mép giấy/bóng đổ
                pad_x = int(bw * 0.025)
                pad_y = int(bh * 0.025)
                x1, y1 = max(0, x + pad_x), max(0, y + pad_y)
                x2, y2 = min(w, x + bw - pad_x), min(h, y + bh - pad_y)
                if (x2 - x1) > 60 and (y2 - y1) > 60:
                    img = img[y1:y2, x1:x2]

    # Bước 2: Crop đúng tỷ lệ khung thẻ (3.04 / 4.59) và căn chuẩn khuôn mặt
    ch, cw = img.shape[:2]
    target_ratio = target_w_px / target_h_px
    cropped = None

    if face_center:
        face_cascade = cv2.CascadeClassifier(cv2.data.haarcascades + "haarcascade_frontalface_default.xml")
        f_gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        faces = face_cascade.detectMultiScale(
            f_gray, scaleFactor=1.1, minNeighbors=5, minSize=(int(cw * 0.15), int(ch * 0.15))
        )
        if len(faces) > 0:
            fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])
            cx = fx + fw / 2.0
            cy = fy + fh * 0.45  # Tâm mắt/mặt chuẩn nằm khoảng 43% từ mép trên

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
    # Tìm dòng tiêu đề chứa chữ "Họ tên" hoặc "Họ và tên"
    header_row = 0
    for idx, row in df_raw.iterrows():
        row_str = " ".join([str(v).lower() for v in row.values if pd.notna(v)])
        if "họ tên" in row_str or "họ và tên" in row_str:
            header_row = idx
            break

    df = pd.read_excel(uploaded_excel, sheet_name=sheet_name, header=header_row)
    df.columns = [str(c).strip() for c in df.columns]

    # Tìm cột họ tên
    name_col = None
    for c in df.columns:
        cl = c.lower()
        if "họ tên" in cl or "họ và tên" in cl:
            name_col = c
            break
    if not name_col:
        return pd.DataFrame()

    # Tìm cột hạng / khóa học / lịch học nếu có
    class_col = None
    for key in ["khóa học", "hạng đào tạo", "lịch học", "hạng", "khóa"]:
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
        # Rút gọn dạng "B01.K19.2026" -> "B01-K19" hoặc giữ nguyên
        result["Hạng_Khóa"] = raw_class.apply(lambda x: re.sub(r"\.20\d{2}$", "", x).replace(".", "-"))
    else:
        result["Hạng_Khóa"] = ""

    result.reset_index(drop=True, inplace=True)
    return result

# ==========================================
# 4. TẠO FILE WORD (DOCX) CHUẨN MẪU THẺ
# ==========================================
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
    """
    Tạo file Word bố trí 2 cột thẻ / hàng (8 thẻ / trang A4),
    đúng kích thước và khung đơn giản như mẫu CE K16.docx.
    """
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(0.8)
    sec.bottom_margin = Cm(0.8)
    sec.left_margin = Cm(0.8)
    sec.right_margin = Cm(0.8)

    # Cài font mặc định Times New Roman
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(11)

    # Bảng ngoài: 2 cột thẻ, ở giữa có 1 cột khe hở nhỏ 0.4cm để cắt dễ dàng
    outer_table = doc.add_table(rows=0, cols=3)
    outer_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    outer_table.autofit = False

    col_card_w = Cm(9.3)
    col_gap_w = Cm(0.6)

    border_style = {"sz": 6, "val": "single", "color": "000000"}
    no_border = {"sz": 0, "val": "none", "color": "auto"}

    for i in range(0, len(cards_data), 2):
        # Mỗi cặp 2 thẻ chiếm 2 hàng trong bảng ngoài (Hàng 0: Tiêu đề, Hàng 1: Ảnh + Thông tin)
        r_head = outer_table.add_row()
        r_body = outer_table.add_row()
        prevent_row_split(r_head)
        prevent_row_split(r_body)

        r_head.height = Cm(1.15)
        r_body.height = Cm(4.65)

        for idx_in_pair, col_start in enumerate([0, 2]):
            item_idx = i + idx_in_pair
            c_head = r_head.cells[col_start]
            c_body = r_body.cells[col_start]
            c_head.width = col_card_w
            c_body.width = col_card_w

            # Xóa border cột giữa
            set_cell_border(r_head.cells[1], top=no_border, bottom=no_border, left=no_border, right=no_border)
            set_cell_border(r_body.cells[1], top=no_border, bottom=no_border, left=no_border, right=no_border)
            r_head.cells[1].width = col_gap_w
            r_body.cells[1].width = col_gap_w

            if item_idx >= len(cards_data):
                set_cell_border(c_head, top=no_border, bottom=no_border, left=no_border, right=no_border)
                set_cell_border(c_body, top=no_border, bottom=no_border, left=no_border, right=no_border)
                continue

            student = cards_data[item_idx]
            full_name = student["name"]
            hang_text = course_override.strip() if course_override.strip() else student["course"]

            # --- Ô TIÊU ĐỀ TRÊN ---
            set_cell_border(c_head, top=border_style, left=border_style, right=border_style, bottom=border_style)
            set_cell_margins(c_head, top=40, bottom=40, left=60, right=60)
            c_head.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p1 = c_head.paragraphs[0]
            p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p1.paragraph_format.space_before = Pt(0)
            p1.paragraph_format.space_after = Pt(1)
            run1 = p1.add_run("TRUNG TÂM GDNN VÀ SHLX")
            run1.font.name = "Times New Roman"
            run1.font.size = Pt(10.5)
            run1.bold = True

            p2 = c_head.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p2.paragraph_format.space_before = Pt(0)
            p2.paragraph_format.space_after = Pt(0)
            run2 = p2.add_run("NGUYỄN TRÌNH")
            run2.font.name = "Times New Roman"
            run2.font.size = Pt(11)
            run2.bold = True

            # --- Ô NỘI DUNG DƯỚI (Chứa bảng con 2 cột: Trái là Ảnh 3.04x4.59cm, Phải là Chữ) ---
            set_cell_border(c_body, top=border_style, left=border_style, right=border_style, bottom=border_style)
            set_cell_margins(c_body, top=0, bottom=0, left=0, right=0)

            inner = c_body.add_table(rows=1, cols=2)
            inner.autofit = False
            c_img = inner.rows[0].cells[0]
            c_txt = inner.rows[0].cells[1]
            c_img.width = Cm(3.06)
            c_txt.width = Cm(6.24)
            inner.rows[0].height = Cm(4.62)

            set_cell_border(c_img, top=no_border, left=no_border, bottom=no_border, right=border_style)
            set_cell_border(c_txt, top=no_border, left=border_style, bottom=no_border, right=no_border)
            set_cell_margins(c_img, top=10, bottom=10, left=10, right=10)
            set_cell_margins(c_txt, top=60, bottom=60, left=60, right=60)

            c_img.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            c_txt.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            # Chèn ảnh đã crop chuẩn 3.04 x 4.59 cm
            p_img = c_img.paragraphs[0]
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(0)
            p_img.paragraph_format.space_after = Pt(0)
            if student["image"] is not None:
                img_buf = io.BytesIO()
                student["image"].save(img_buf, format="PNG")
                img_buf.seek(0)
                p_img.add_run().add_picture(img_buf, width=Cm(3.02), height=Cm(4.56))
            else:
                r_noimg = p_img.add_run("(Chưa có ảnh)")
                r_noimg.font.size = Pt(9)
                r_noimg.italic = True

            # Chèn chữ bên phải
            p_t1 = c_txt.paragraphs[0]
            p_t1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t1.paragraph_format.space_before = Pt(0)
            p_t1.paragraph_format.space_after = Pt(8)
            rt1 = p_t1.add_run("HỌC VIÊN TẬP LÁI XE")
            rt1.font.name = "Times New Roman"
            rt1.font.size = Pt(14)
            rt1.bold = True

            p_t2 = c_txt.add_paragraph()
            p_t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t2.paragraph_format.space_before = Pt(0)
            p_t2.paragraph_format.space_after = Pt(8)
            rt2 = p_t2.add_run(full_name)
            rt2.font.name = "Times New Roman"
            rt2.font.size = Pt(15.5)
            rt2.bold = True
            rt2.font.color.rgb = RGBColor(0, 0, 0)

            p_t3 = c_txt.add_paragraph()
            p_t3.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t3.paragraph_format.space_before = Pt(0)
            p_t3.paragraph_format.space_after = Pt(0)
            rt3 = p_t3.add_run(f"TẬP LÁI XE HẠNG: {hang_text}")
            rt3.font.name = "Times New Roman"
            rt3.font.size = Pt(13)
            rt3.bold = True

        # Thêm 1 dòng trống mỏng ngăn cách các hàng thẻ
        r_space = outer_table.add_row()
        r_space.height = Cm(0.25)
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

# Đọc và lập chỉ mục toàn bộ ảnh tải lên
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

# Xử lý ghép nối và hiển thị kết quả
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

    # Hiển thị bảng đối chiếu
    summary_df = pd.DataFrame([
        {"STT": idx + 1, "Họ và tên": c["name"], "Hạng/Khóa": course_override or c["course"], "File ảnh khớp": c["file"], "Trạng thái": c["status"]}
        for idx, c in enumerate(cards_data)
    ])
    st.dataframe(summary_df, use_container_width=True, height=250)

    # Xem trước 6 thẻ đầu tiên đã crop
    preview_items = [c for c in cards_data if c["image"] is not None][:6]
    if preview_items:
        st.write("**Xem trước ảnh sau khi tự động nắn thẳng & crop chuẩn khung thẻ:**")
        cols = st.columns(len(preview_items))
        for col, item in zip(cols, preview_items):
            with col:
                st.image(item["image"], caption=f"{item['name']}\n({course_override or item['course']})", use_container_width=True)

    # Nút tạo và tải file Word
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