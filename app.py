import io
import json
import re
import shutil
import tempfile
import unicodedata
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from openpyxl import load_workbook
from PIL import Image, ImageOps
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
import streamlit as st

BASE = Path(tempfile.gettempdir()) / 'the_hoc_vien_workspace'
BASE.mkdir(parents=True, exist_ok=True)
ALLOWED_IMAGES = {'.jpg', '.jpeg', '.png', '.webp'}

# Kích thước lấy theo bố cục thẻ mẫu CE K16 (A4, 2 cột x 4 hàng).
# Mỗi thẻ: rộng 9,7 cm, cao 6,25 cm; đường viền cắt bao quanh.
CARD_W_CM = 9.7
CARD_H_CM = 6.25
GAP_X_CM = 0.7
GAP_Y_CM = 0.45
LEFT_CM = 0.45
TOP_CM = 0.4


def secure_filename(name):
    name = Path(str(name)).name
    return re.sub(r'[^A-Za-z0-9._-]+', '_', name) or 'upload'


def norm(s):
    s = unicodedata.normalize('NFD', str(s or ''))
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn')
    s = s.replace('Đ', 'D').replace('đ', 'd').upper()
    return re.sub(r'[^A-Z0-9]+', '', s)


def norm_num(val):
    s = str(val or '').strip()
    if not s:
        return ''
    try:
        num = float(s)
        if num.is_integer():
            return str(int(num))
    except ValueError:
        pass
    m = re.match(r'^0*(\d+)$', s)
    return m.group(1) if m else s


def get_job_state():
    state = st.session_state.get('card_job')
    if not isinstance(state, dict):
        return None
    job_dir = Path(state.get('dir', ''))
    if not job_dir.exists():
        return None
    return state


def get_job_data():
    state = get_job_state()
    if state and isinstance(state.get('data'), dict):
        return state['data']
    job_dir = Path(state['dir']) if state else None
    if job_dir:
        f = job_dir / 'data.json'
        if f.exists():
            return json.loads(f.read_text(encoding='utf-8'))
    return None


def save_job_data(data):
    state = get_job_state()
    if not state:
        return
    state['data'] = data
    f = Path(state['dir']) / 'data.json'
    f.write_text(json.dumps(data, ensure_ascii=False), encoding='utf-8')


def read_students(xlsx_path):
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb['CE'] if 'CE' in wb.sheetnames else wb[wb.sheetnames[0]]
    header_row = None
    headers = {}
    for ri in range(1, min(ws.max_row, 20) + 1):
        vals = [str(c.value or '').strip().lower() for c in ws[ri]]
        if any('họ và tên' in v or 'ho va ten' in v for v in vals):
            header_row = ri
            for ci, v in enumerate(vals, 1):
                if 'họ và tên' in v or 'ho va ten' in v:
                    headers['name'] = ci
                if v == 'stt':
                    headers['stt'] = ci
                if 'ngày sinh' in v or 'ngay sinh' in v:
                    headers['dob'] = ci
            break
    if not header_row or 'name' not in headers:
        raise ValueError('Không tìm thấy cột Họ và tên trong file Excel.')

    students = []
    for row in range(header_row + 1, ws.max_row + 1):
        name = ws.cell(row, headers['name']).value
        if not name or not str(name).strip():
            continue
        stt_raw = ws.cell(row, headers.get('stt', 1)).value
        stt_text = str(stt_raw).strip() if stt_raw is not None and str(stt_raw).strip() else str(len(students) + 1)
        students.append({
            'stt': stt_text,
            'name': str(name).strip(),
            'photo': None,
            'source': '',
        })

    title = ' '.join(str(ws.cell(r, 1).value or '') for r in range(1, min(header_row, 4) + 1))
    m = re.search(r'\b([A-Z]{1,3})\s*(?:KHÓA|KHOA)\s*(\d+)', title.upper())
    default_class = f'{m.group(1)}-{m.group(2)}' if m else ''
    return students, default_class


def extract_images(archive_path, outdir):
    outdir.mkdir(parents=True, exist_ok=True)
    ext = Path(archive_path).suffix.lower()
    if ext == '.zip':
        with zipfile.ZipFile(archive_path) as z:
            for info in z.infolist():
                if info.is_dir() or info.filename.startswith('__MACOSX/'):
                    continue
                if Path(info.filename).suffix.lower() not in ALLOWED_IMAGES:
                    continue
                name = Path(info.filename).name
                target = outdir / secure_filename(name)
                with z.open(info) as src, open(target, 'wb') as dst:
                    shutil.copyfileobj(src, dst)
    else:
        raise ValueError('Chỉ hỗ trợ ZIP. Có thể tải lên nhiều ảnh JPG/PNG/WEBP cùng lúc.')
    return sorted([p for p in outdir.iterdir() if p.suffix.lower() in ALLOWED_IMAGES])


def strip_leading_number(stem):
    return re.sub(r'^\s*\d+[\s._-]*', '', stem)


def match_photos(students, image_paths):
    used = set()
    unmatched = []
    by_name = {}
    by_num = {}

    for p in image_paths:
        stem_clean = strip_leading_number(p.stem)
        norm_stem = norm(stem_clean)
        if norm_stem and norm_stem not in by_name:
            by_name[norm_stem] = p

        m = re.match(r'^\s*(\d+)[\s._-]*(.*)$', p.stem)
        if m:
            num_key = norm_num(m.group(1))
            if num_key and num_key not in by_num:
                by_num[num_key] = p

    for st in students:
        key = norm(st['name'])
        candidate = by_name.get(key)
        if candidate is None:
            stt_key = norm_num(st['stt'])
            num_cand = by_num.get(stt_key)
            if num_cand:
                rem = norm(strip_leading_number(num_cand.stem))
                # Chỉ ghép theo STT nếu phần tên trùng hoặc không có chữ cái tên khác
                if not rem or rem == key:
                    candidate = num_cand
        if candidate and candidate not in used:
            st['photo'] = str(candidate)
            st['source'] = candidate.name
            used.add(candidate)

    for p in image_paths:
        if p not in used:
            unmatched.append(p)
    return students, unmatched


def register_font():
    candidates = [
        '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
        '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',
    ]
    if all(Path(p).exists() for p in candidates):
        if 'DV' not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont('DV', candidates[0]))
        if 'DV-Bold' not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont('DV-Bold', candidates[1]))
        return True
    return False


def make_pdf(data, out):
    font_ok = register_font()
    regular = 'DV' if font_ok else 'Helvetica'
    bold = 'DV-Bold' if font_ok else 'Helvetica-Bold'
    W, H = A4
    c = canvas.Canvas(str(out), pagesize=A4)
    cardw = CARD_W_CM * cm
    cardh = CARD_H_CM * cm
    gapx = GAP_X_CM * cm
    gapy = GAP_Y_CM * cm
    left = LEFT_CM * cm
    top = TOP_CM * cm
    students = data['students']

    for idx, st in enumerate(students):
        pos = idx % 8
        col = pos % 2
        row = pos // 2
        x = left + col * (cardw + gapx)
        y = H - top - cardh - (row * (cardh + gapy))

        c.setLineWidth(0.8)
        c.rect(x, y, cardw, cardh)
        header_h = 1.3 * cm
        c.line(x, y + cardh - header_h, x + cardw, y + cardh - header_h)
        c.setFont(regular, 8.5)
        c.drawCentredString(x + cardw / 2, y + cardh - 0.42 * cm, str(data.get('center', '')))
        c.drawCentredString(x + cardw / 2, y + cardh - 0.88 * cm, 'NGUYỄN TRÌNH')

        photo_w = 3.2 * cm
        c.line(x + photo_w, y, x + photo_w, y + cardh - header_h)
        if st.get('photo') and Path(st['photo']).exists():
            try:
                im = Image.open(st['photo'])
                im = ImageOps.exif_transpose(im).convert('RGB')
                im = ImageOps.fit(
                    im,
                    (int(photo_w * 180), int((cardh - header_h) * 180)),
                    method=Image.Resampling.LANCZOS,
                )
                bio = io.BytesIO()
                im.save(bio, format='JPEG', quality=92)
                bio.seek(0)
                c.drawImage(
                    ImageReader(bio),
                    x + 0.02 * cm,
                    y + 0.02 * cm,
                    width=photo_w - 0.04 * cm,
                    height=cardh - header_h - 0.04 * cm,
                )
            except Exception:
                pass

        tx = x + photo_w + 0.12 * cm
        tw = cardw - photo_w - 0.24 * cm
        mid = y + (cardh - header_h) / 2
        c.setFont(bold, 10)
        c.drawCentredString(tx + tw / 2, mid + 0.55 * cm, 'HỌC VIÊN TẬP LÁI XE')

        name = str(st.get('name', '')).upper()
        fs = 10.0
        while pdfmetrics.stringWidth(name, bold, fs) > tw and fs > 7.0:
            fs -= 0.5
        c.setFont(bold, fs)
        c.drawCentredString(tx + tw / 2, mid + 0.05 * cm, name)

        c.setFont(bold, 9.5)
        c.drawCentredString(tx + tw / 2, mid - 0.55 * cm, 'TẬP LÁI XE HẠNG: ' + str(data.get('class_label', '')))

        if pos == 7 or idx == len(students) - 1:
            c.showPage()
    c.save()


def make_docx(data, out):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(0.4)
    sec.bottom_margin = Cm(2.95)
    sec.left_margin = Cm(0.45)
    sec.right_margin = Cm(0.45)

    students = data['students']
    for start in range(0, len(students), 8):
        chunk = students[start:start + 8]
        grid = doc.add_table(rows=4, cols=2)
        grid.alignment = WD_TABLE_ALIGNMENT.CENTER
        grid.autofit = False
        for row in grid.rows:
            row.height = Cm(6.25)
            for cell in row.cells:
                cell.width = Cm(9.7)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        for j, st in enumerate(chunk):
            cell = grid.cell(j // 2, j % 2)
            cell.text = ''
            head = cell.paragraphs[0]
            head.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rr = head.add_run(str(data.get('center', '')) + '\nNGUYỄN TRÌNH')
            rr.font.name = 'Times New Roman'
            rr.font.size = Pt(9)

            nested = cell.add_table(rows=1, cols=2)
            nested.autofit = False
            nested.columns[0].width = Cm(3.2)
            nested.columns[1].width = Cm(6.25)

            piccell = nested.cell(0, 0)
            piccell.width = Cm(3.2)
            piccell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if st.get('photo') and Path(st['photo']).exists():
                pp = piccell.paragraphs[0]
                pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                try:
                    pp.add_run().add_picture(st['photo'], width=Cm(3.0), height=Cm(4.9))
                except Exception:
                    pp.add_run('ẢNH')
            else:
                piccell.text = 'CHƯA CÓ ẢNH'

            txt = nested.cell(0, 1)
            txt.width = Cm(6.25)
            txt.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            txt.text = ''
            p = txt.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            lines = [
                ('HỌC VIÊN TẬP LÁI XE\n', 12),
                (str(st.get('name', '')).upper() + '\n', 12),
                ('TẬP LÁI XE HẠNG: ' + str(data.get('class_label', '')), 11),
            ]
            for textval, size in lines:
                r = p.add_run(textval)
                r.bold = True
                r.font.name = 'Times New Roman'
                r.font.size = Pt(size)

        if start + 8 < len(students):
            doc.add_page_break()
    doc.save(out)


# ---------------- STREAMLIT USER INTERFACE ----------------
st.set_page_config(page_title='Tạo thẻ học viên Nguyễn Trình', page_icon='🪪', layout='wide')
st.title('🪪 TẠO THẺ HỌC VIÊN – NGUYỄN TRÌNH')
st.caption('Mẫu thẻ CE K16 • Ghép ảnh theo tên • Kiểm tra trước khi xuất • In A4')

with st.sidebar:
    st.header('Hướng dẫn nhanh')
    st.markdown(
        '1. Tải Excel danh sách học viên.\n'
        '2. Tải ZIP ảnh hoặc chọn nhiều ảnh.\n'
        '3. Kiểm tra ảnh ghép.\n'
        '4. Xuất PDF hoặc Word.'
    )
    st.warning('Hãy tải file kết quả về máy sau khi tạo. Phiên làm việc không phải nơi lưu hồ sơ lâu dài.')

if 'card_job' not in st.session_state:
    st.session_state.card_job = None
if 'pdf_ready' not in st.session_state:
    st.session_state.pdf_ready = False
if 'docx_ready' not in st.session_state:
    st.session_state.docx_ready = False

st.subheader('1. Tải dữ liệu đầu vào')
excel_file = st.file_uploader('Danh sách học viên Excel (.xlsx)', type=['xlsx'])
col_a, col_b = st.columns(2)
with col_a:
    zip_file = st.file_uploader('Ảnh học viên dạng ZIP (khuyến nghị)', type=['zip'])
with col_b:
    image_files = st.file_uploader(
        'Hoặc chọn nhiều ảnh JPG / PNG / WEBP',
        type=['jpg', 'jpeg', 'png', 'webp'],
        accept_multiple_files=True,
    )

if st.button('ĐỌC DANH SÁCH VÀ GHÉP ẢNH', type='primary', use_container_width=True):
    if not excel_file:
        st.error('Bạn cần tải file Excel danh sách học viên.')
    else:
        old_state = get_job_state()
        if old_state:
            shutil.rmtree(Path(old_state['dir']), ignore_errors=True)

        job = Path(tempfile.mkdtemp(prefix='streamlit_cards_', dir=str(BASE)))
        uploads = job / 'uploads'
        photos = job / 'photos'
        uploads.mkdir()
        photos.mkdir()
        try:
            xlsx_path = uploads / secure_filename(excel_file.name)
            xlsx_path.write_bytes(excel_file.getvalue())
            students, default_class = read_students(xlsx_path)
            xlsx_path.unlink(missing_ok=True)

            paths = []
            if zip_file:
                zip_path = uploads / secure_filename(zip_file.name)
                zip_path.write_bytes(zip_file.getvalue())
                paths.extend(extract_images(zip_path, photos))
                zip_path.unlink(missing_ok=True)

            for uploaded in image_files or []:
                if Path(uploaded.name).suffix.lower() in ALLOWED_IMAGES:
                    target = photos / secure_filename(uploaded.name)
                    target.write_bytes(uploaded.getvalue())
                    paths.append(target)

            # Loại bỏ trùng đường dẫn nếu có
            unique_paths = list(dict.fromkeys(paths))
            students, unmatched = match_photos(students, unique_paths)
            data = {
                'students': students,
                'unmatched': [str(p) for p in unmatched],
                'class_label': default_class or 'CE',
                'center': 'TRUNG TÂM GDNN VÀ SHLX',
            }
            st.session_state.card_job = {'dir': str(job), 'data': data}
            st.session_state.pdf_ready = False
            st.session_state.docx_ready = False
            save_job_data(data)
            st.success(f'Đã đọc {len(students)} học viên và nhận {len(unique_paths)} ảnh.')
        except Exception as exc:
            shutil.rmtree(job, ignore_errors=True)
            st.session_state.card_job = None
            st.error(f'Không xử lý được dữ liệu: {exc}')

job_state = get_job_state()
if job_state:
    job_dir = Path(job_state['dir'])
    data = job_state['data']
    photos_dir = job_dir / 'photos'
    photo_paths = sorted([p for p in photos_dir.iterdir() if p.suffix.lower() in ALLOWED_IMAGES])
    photo_options = ['(Không chọn ảnh)'] + [str(p) for p in photo_paths]

    st.divider()
    st.subheader('2. Kiểm tra và xác nhận ghép ảnh')
    c1, c2 = st.columns(2)
    with c1:
        data['class_label'] = st.text_input('Khóa / hạng hiển thị trên thẻ', value=data.get('class_label', 'CE'))
    with c2:
        data['center'] = st.text_input('Tên trung tâm', value=data.get('center', 'TRUNG TÂM GDNN VÀ SHLX'))

    for i, student in enumerate(data['students']):
        current = str(Path(student['photo'])) if student.get('photo') else '(Không chọn ảnh)'
        default_index = photo_options.index(current) if current in photo_options else 0

        left, middle, right = st.columns([0.6, 2.4, 4])
        with left:
            st.write(f"**{student['stt']}**")
        with middle:
            st.write(student['name'])
        with right:
            chosen = st.selectbox(
                'Ảnh học viên',
                photo_options,
                index=default_index,
                format_func=lambda x: '(Không chọn ảnh)' if x == '(Không chọn ảnh)' else Path(x).name,
                key=f'photo_select_{i}',
                label_visibility='collapsed',
            )
            new_photo = None if chosen == '(Không chọn ảnh)' else chosen
            if new_photo != student.get('photo'):
                student['photo'] = new_photo
                st.session_state.pdf_ready = False
                st.session_state.docx_ready = False

    missing = sum(1 for st in data['students'] if not st.get('photo'))
    save_job_data(data)

    if data.get('unmatched'):
        with st.expander(f"Ảnh chưa ghép tự động ({len(data['unmatched'])})"):
            st.write(', '.join(Path(p).name for p in data['unmatched']))
    st.info(f"Tổng học viên: {len(data['students'])} • Chưa có ảnh: {missing}")
    if missing:
        st.warning('Còn học viên chưa có ảnh. Hãy kiểm tra và chọn đúng ảnh trước khi in.')

    st.divider()
    st.subheader('3. Xuất thẻ theo mẫu CE K16')
    pdf_path = job_dir / 'the_hoc_vien_CE_K16.pdf'
    docx_path = job_dir / 'the_hoc_vien_CE_K16.docx'
    out1, out2 = st.columns(2)
    with out1:
        if st.button('TẠO PDF A4', use_container_width=True):
            try:
                make_pdf(data, pdf_path)
                st.session_state.pdf_ready = True
            except Exception as exc:
                st.session_state.pdf_ready = False
                st.error(f'Lỗi tạo PDF: {exc}')
        if st.session_state.get('pdf_ready') and pdf_path.exists():
            st.download_button(
                '⬇️ TẢI PDF ĐỂ IN',
                pdf_path.read_bytes(),
                file_name=pdf_path.name,
                mime='application/pdf',
                use_container_width=True,
            )
    with out2:
        if st.button('TẠO WORD', use_container_width=True):
            try:
                make_docx(data, docx_path)
                st.session_state.docx_ready = True
            except Exception as exc:
                st.session_state.docx_ready = False
                st.error(f'Lỗi tạo Word: {exc}')
        if st.session_state.get('docx_ready') and docx_path.exists():
            st.download_button(
                '⬇️ TẢI FILE WORD',
                docx_path.read_bytes(),
                file_name=docx_path.name,
                mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                use_container_width=True,
            )
    st.caption('In PDF trên giấy A4, chọn Actual Size / 100%, tắt Fit to page. Kích thước tham chiếu CE K16: 9,7 × 6,25 cm/thẻ.')
