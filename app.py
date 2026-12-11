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

# Kích thước tham chiếu CE K16 (A4, 2 cột x 4 hàng): 9,7 x 6,25 cm/thẻ
CARD_W_CM = 9.7
CARD_H_CM = 6.25
GAP_X_CM = 0.7
GAP_Y_CM = 0.45
LEFT_CM = 0.45
TOP_CM = 0.4


def clean_text(s):
    # Xóa các ký tự xuống dòng \n, \r bị dính trong dữ liệu hoặc tên file
    s = str(s or '').replace('\\n', ' ').replace('\\r', ' ')
    s = re.sub(r'[\r\n]+', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()


def secure_filename(name):
    name = Path(clean_text(name)).name
    return re.sub(r'[^A-Za-z0-9._-]+', '_', name) or 'upload'


def fold_vietnamese(s):
    s = unicodedata.normalize('NFD', clean_text(s))
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn')
    s = s.replace('Đ', 'D').replace('đ', 'd').upper()
    return s


def norm_strict(s):
    return re.sub(r'[^A-Z0-9]+', '', fold_vietnamese(s))


def tokenize_name(s):
    # Tách từ theo khoảng trắng hoặc dấu gạch dưới/gạch ngang/chấm
    folded = fold_vietnamese(s)
    return [t for t in re.split(r'[^A-Z0-9]+', folded) if t]


def name_similarity(student_name, file_stem):
    """
    Tính điểm khớp giữa tên học viên và tên file ảnh (đã bỏ số STT đầu).
    Hỗ trợ cả trường hợp tên file bị mất dấu hoặc đổi ký tự có dấu thành '_'.
    """
    s_strict = norm_strict(student_name)
    f_strict = norm_strict(file_stem)
    if not s_strict or not f_strict:
        return 0.0
    if s_strict == f_strict:
        return 1.0

    s_tokens = tokenize_name(student_name)
    f_tokens = tokenize_name(file_stem)
    if not s_tokens or not f_tokens:
        return 0.0

    # So khớp từng âm tiết (token) cho phép ký tự thiếu/khác do lỗi dấu '_'
    matched_tokens = 0
    for st_tok in s_tokens:
        best_tok = 0.0
        for ft_tok in f_tokens:
            if st_tok == ft_tok:
                best_tok = 1.0
                break
            # Ví dụ NGUYEN vs NGUY_N -> NGUY và N đều nằm trong NGUYEN
            if len(ft_tok) >= 2 and ft_tok in st_tok:
                best_tok = max(best_tok, len(ft_tok) / len(st_tok))
            elif len(st_tok) >= 2 and st_tok in ft_tok:
                best_tok = max(best_tok, len(st_tok) / len(ft_tok))
            else:
                # So khớp ký tự đầu và cuối của âm tiết
                if st_tok[0] == ft_tok[0] and st_tok[-1] == ft_tok[-1] and len(st_tok) == len(ft_tok):
                    same_pos = sum(1 for a, b in zip(st_tok, ft_tok) if a == b)
                    best_tok = max(best_tok, same_pos / len(st_tok))
        matched_tokens += best_tok

    score = matched_tokens / max(len(s_tokens), len(f_tokens))
    # Ưu tiên khớp tên cuối (tên gọi chính)
    last_s = s_tokens[-1]
    if any(last_s == ft or (len(ft) >= 2 and ft in last_s) for ft in f_tokens):
        score += 0.15
    return min(score, 1.0)


def get_job_state():
    state = st.session_state.get('card_job')
    if not isinstance(state, dict):
        return None
    job_dir = Path(state.get('dir', ''))
    if not job_dir.exists():
        return None
    return state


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
        vals = [clean_text(c.value).lower() for c in ws[ri]]
        if any('họ và tên' in v or 'ho va ten' in v for v in vals):
            header_row = ri
            for ci, v in enumerate(vals, 1):
                if 'họ và tên' in v or 'ho va ten' in v:
                    headers['name'] = ci
                if v == 'stt':
                    headers['stt'] = ci
            break
    if not header_row or 'name' not in headers:
        raise ValueError('Không tìm thấy cột Họ và tên trong file Excel.')

    students = []
    for row in range(header_row + 1, ws.max_row + 1):
        raw_name = ws.cell(row, headers['name']).value
        name = clean_text(raw_name)
        if not name:
            continue
        stt_raw = ws.cell(row, headers.get('stt', 1)).value
        stt_clean = clean_text(stt_raw)
        if stt_clean:
            try:
                num = float(stt_clean)
                stt_text = str(int(num)) if num.is_integer() else stt_clean
            except ValueError:
                stt_text = stt_clean
        else:
            stt_text = str(len(students) + 1)

        students.append({
            'stt': stt_text,
            'name': name,
            'photo': None,
            'source': '',
        })

    title = ' '.join(clean_text(ws.cell(r, 1).value) for r in range(1, min(header_row, 4) + 1))
    m = re.search(r'\b([A-Z]{1,3})\s*(?:KHÓA|KHOA)\s*(\d+)', fold_vietnamese(title))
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


def split_leading_number_and_name(stem):
    m = re.match(r'^\s*0*(\d+)[\s._-]*(.*)$', clean_text(stem))
    if m:
        return m.group(1), m.group(2).strip()
    return '', clean_text(stem)


def match_photos(students, image_paths):
    used = set()
    unmatched = []

    # 1. Ghép theo độ tương đồng tên trước (ưu tiên khớp cao nhất)
    scored_pairs = []
    for s_idx, st in enumerate(students):
        for p_idx, p in enumerate(image_paths):
            _, name_part = split_leading_number_and_name(p.stem)
            score = name_similarity(st['name'], name_part or p.stem)
            if score >= 0.72:
                scored_pairs.append((score, s_idx, p_idx, p))

    scored_pairs.sort(key=lambda x: (-x[0], x[1], x[2]))
    for score, s_idx, p_idx, p in scored_pairs:
        st = students[s_idx]
        if not st.get('photo') and p not in used:
            st['photo'] = str(p)
            st['source'] = p.name
            used.add(p)

    # 2. Nếu ảnh chỉ đánh số STT (không có chữ tên) và đúng STT học viên thì mới ghép theo STT
    by_num_only = {}
    for p in image_paths:
        if p in used:
            continue
        num_part, name_part = split_leading_number_and_name(p.stem)
        if num_part and not norm_strict(name_part):
            by_num_only.setdefault(num_part, p)

    for st in students:
        if not st.get('photo'):
            stt_key = split_leading_number_and_name(st['stt'])[0] or clean_text(st['stt'])
            cand = by_num_only.get(stt_key)
            if cand and cand not in used:
                st['photo'] = str(cand)
                st['source'] = cand.name
                used.add(cand)

    for p in image_paths:
        if p not in used:
            unmatched.append(p)
    return students, unmatched


def find_vietnamese_font_pair():
    pairs = [
        (
            '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
            '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',
        ),
        (
            '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
            '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf',
        ),
        (
            'C:/Windows/Fonts/arial.ttf',
            'C:/Windows/Fonts/arialbd.ttf',
        ),
        (
            'C:/Windows/Fonts/times.ttf',
            'C:/Windows/Fonts/timesbd.ttf',
        ),
    ]
    for reg, bld in pairs:
        if Path(reg).exists() and Path(bld).exists():
            return reg, bld
    return None, None


def register_font():
    reg, bld = find_vietnamese_font_pair()
    if reg and bld:
        if 'VN-Reg' not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont('VN-Reg', reg))
        if 'VN-Bold' not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont('VN-Bold', bld))
        return True
    return False


def make_pdf(data, out):
    font_ok = register_font()
    regular = 'VN-Reg' if font_ok else 'Helvetica'
    bold = 'VN-Bold' if font_ok else 'Helvetica-Bold'

    W, H = A4
    c = canvas.Canvas(str(out), pagesize=A4)
    cardw = CARD_W_CM * cm
    cardh = CARD_H_CM * cm
    gapx = GAP_X_CM * cm
    gapy = GAP_Y_CM * cm
    left = LEFT_CM * cm
    top = TOP_CM * cm
    students = data['students']
    center_text = clean_text(data.get('center', ''))
    class_text = clean_text(data.get('class_label', ''))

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
        c.drawCentredString(x + cardw / 2, y + cardh - 0.42 * cm, center_text)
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

        name = clean_text(st.get('name', '')).upper()
        fs = 10.0
        while pdfmetrics.stringWidth(name, bold, fs) > tw and fs > 7.0:
            fs -= 0.5
        c.setFont(bold, fs)
        c.drawCentredString(tx + tw / 2, mid + 0.05 * cm, name)

        c.setFont(bold, 9.5)
        c.drawCentredString(tx + tw / 2, mid - 0.55 * cm, 'TẬP LÁI XE HẠNG: ' + class_text)

        if pos == 7 or idx == len(students) - 1:
            c.showPage()
    c.save()
    return font_ok


def add_lines(paragraph, lines, font_size, bold=False, font_name='Times New Roman'):
    for idx, line in enumerate(lines):
        r = paragraph.add_run(clean_text(line))
        r.bold = bold
        r.font.name = font_name
        r.font.size = Pt(font_size)
        if idx < len(lines) - 1:
            r.add_break()


def make_docx(data, out):
    doc = Document()
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Times New Roman'
    normal_style.font.size = Pt(11)

    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(0.4)
    sec.bottom_margin = Cm(2.95)
    sec.left_margin = Cm(0.45)
    sec.right_margin = Cm(0.45)

    students = data['students']
    center_text = clean_text(data.get('center', ''))
    class_text = clean_text(data.get('class_label', ''))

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
            add_lines(head, [center_text, 'NGUYỄN TRÌNH'], font_size=9, bold=False)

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
                    add_lines(pp, ['ẢNH'], font_size=10, bold=True)
            else:
                pp = piccell.paragraphs[0]
                pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                add_lines(pp, ['CHƯA CÓ ẢNH'], font_size=9, bold=False)

            txt = nested.cell(0, 1)
            txt.width = Cm(6.25)
            txt.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = txt.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

            student_name = clean_text(st.get('name', '')).upper()
            r1 = p.add_run('HỌC VIÊN TẬP LÁI XE')
            r1.bold = True
            r1.font.name = 'Times New Roman'
            r1.font.size = Pt(12)
            r1.add_break()

            r2 = p.add_run(student_name)
            r2.bold = True
            r2.font.name = 'Times New Roman'
            r2.font.size = Pt(12)
            r2.add_break()

            r3 = p.add_run('TẬP LÁI XE HẠNG: ' + class_text)
            r3.bold = True
            r3.font.name = 'Times New Roman'
            r3.font.size = Pt(11)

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
        data['class_label'] = clean_text(
            st.text_input('Khóa / hạng hiển thị trên thẻ', value=data.get('class_label', 'CE'))
        )
    with c2:
        data['center'] = clean_text(
            st.text_input('Tên trung tâm', value=data.get('center', 'TRUNG TÂM GDNN VÀ SHLX'))
        )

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
                font_ok = make_pdf(data, pdf_path)
                st.session_state.pdf_ready = True
                if not font_ok:
                    st.warning('Không tìm thấy font tiếng Việt trên hệ thống nên PDF có thể thiếu dấu; hãy ưu tiên tải file Word để in hoặc thêm `fonts-dejavu-core` vào `packages.txt`.')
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
