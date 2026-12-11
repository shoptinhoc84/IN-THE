import os, re, io, zipfile, tempfile, shutil, unicodedata
from pathlib import Path
from openpyxl import load_workbook
from PIL import Image, ImageOps
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT

BASE = Path(tempfile.gettempdir()) / 'the_hoc_vien_workspace'
BASE.mkdir(exist_ok=True)
ALLOWED_IMAGES = {'.jpg', '.jpeg', '.png', '.webp'}

def secure_filename(name):
    name = Path(str(name)).name
    return re.sub(r'[^A-Za-z0-9._-]+', '_', name) or 'upload'



def norm(s):
    s = unicodedata.normalize('NFD', str(s or ''))
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn')
    s = s.replace('Đ','D').replace('đ','d').upper()
    return re.sub(r'[^A-Z0-9]+', '', s)


def get_user_dir():
    key = session.get('job')
    if not key: return None
    p = BASE / key
    return p if p.exists() else None


def read_students(xlsx_path):
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb['CE'] if 'CE' in wb.sheetnames else wb[wb.sheetnames[0]]
    header_row = None
    headers = {}
    for ri in range(1, min(ws.max_row, 20)+1):
        vals = [str(c.value or '').strip().lower() for c in ws[ri]]
        if any('họ và tên' in v or 'ho va ten' in v for v in vals):
            header_row = ri
            for ci, v in enumerate(vals, 1):
                if 'họ và tên' in v or 'ho va ten' in v: headers['name'] = ci
                if v == 'stt': headers['stt'] = ci
                if 'ngày sinh' in v or 'ngay sinh' in v: headers['dob'] = ci
            break
    if not header_row or 'name' not in headers:
        raise ValueError('Không tìm thấy cột Họ và tên trong file Excel.')
    students=[]
    for row in range(header_row+1, ws.max_row+1):
        name = ws.cell(row, headers['name']).value
        if not name: continue
        stt = ws.cell(row, headers.get('stt', 1)).value
        students.append({'stt': str(stt or len(students)+1), 'name': str(name).strip(), 'photo': None, 'source': ''})
    title = ' '.join(str(ws.cell(r,1).value or '') for r in range(1, min(header_row,4)+1))
    # derive class label; allow user to override in form
    m = re.search(r'\b([A-Z]{1,3})\s*(?:KHÓA|KHOA)\s*(\d+)', title.upper())
    default_class = f'{m.group(1)}-{m.group(2)}' if m else ''
    return students, default_class


def extract_images(archive_path, outdir):
    outdir.mkdir(exist_ok=True)
    ext = Path(archive_path).suffix.lower()
    if ext == '.zip':
        with zipfile.ZipFile(archive_path) as z:
            for info in z.infolist():
                if info.is_dir() or Path(info.filename).suffix.lower() not in ALLOWED_IMAGES: continue
                # prevent zip-slip
                name = Path(info.filename).name
                target = outdir / secure_filename(name)
                with z.open(info) as src, open(target, 'wb') as dst: shutil.copyfileobj(src,dst)
    else:
        raise ValueError('Chỉ hỗ trợ ZIP. Có thể tải lên nhiều ảnh JPG/PNG/WEBP cùng lúc.')
    return sorted([p for p in outdir.iterdir() if p.suffix.lower() in ALLOWED_IMAGES])


def match_photos(students, image_paths):
    used=set(); unmatched=[]
    by_name={}
    for p in image_paths:
        stem=re.sub(r'^\s*\d+\s*','',p.stem)
        by_name[norm(stem)]=p
    by_num={}
    for p in image_paths:
        m=re.match(r'^\s*(\d+)\s+',p.stem)
        if m: by_num[m.group(1)]=p
    for st in students:
        key=norm(st['name']); candidate=by_name.get(key)
        if candidate is None:
            # Accept a leading roster number only when the remainder exactly matches the name.
            candidate=by_num.get(st['stt'])
            if candidate and norm(re.sub(r'^\s*\d+\s*','',candidate.stem)) != key: candidate=None
        if candidate and candidate not in used:
            st['photo']=str(candidate); st['source']=candidate.name; used.add(candidate)
    for p in image_paths:
        if p not in used: unmatched.append(p)
    return students, unmatched


def get_job_data():
    d=get_user_dir()
    if not d: return None
    import json
    f=d/'data.json'
    return json.loads(f.read_text(encoding='utf-8')) if f.exists() else None


def save_job_data(data):
    import json
    (get_user_dir()/'data.json').write_text(json.dumps(data,ensure_ascii=False),encoding='utf-8')

def register_font():
    regular_candidates = [
        '/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf',
    ]
    bold_candidates = [
        '/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf',
    ]
    regular = next((p for p in regular_candidates if Path(p).exists()), None)
    bold = next((p for p in bold_candidates if Path(p).exists()), None)
    if not regular or not bold:
        raise RuntimeError(
            'Không tìm thấy font DejaVu hỗ trợ tiếng Việt. '
            'Kiểm tra packages.txt phải có fonts-dejavu-core rồi khởi động lại ứng dụng.'
        )
    if 'NTRegular' not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont('NTRegular', regular))
    if 'NTBold' not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont('NTBold', bold))
    return 'NTRegular', 'NTBold'


# Kích thước lấy theo bố cục thẻ mẫu CE K16 (A4, 2 cột x 4 hàng).
# Mỗi thẻ: rộng 9,7 cm, cao 6,25 cm; đường viền cắt bao quanh.
PAGE_W_CM = 21.59
PAGE_H_CM = 27.94
CARD_W_CM = 9.306
CARD_H_CM = 5.816
HEADER_H_CM = 1.228
BODY_H_CM = 4.588
PHOTO_W_CM = 3.055
TEXT_W_CM = 6.251
GAP_X_CM = 0.68
GAP_Y_CM = 0.25
LEFT_CM = 1.0
TOP_CM = 1.0

def prepare_photo(photo_path):
    """Đưa ảnh về đúng ô ảnh mẫu CE K16, giữ tỷ lệ, không kéo méo/cắt mất đầu vai."""
    im = Image.open(photo_path)
    im = ImageOps.exif_transpose(im)
    if im.mode in ('RGBA', 'LA') or (im.mode == 'P' and 'transparency' in im.info):
        rgba = im.convert('RGBA')
        white = Image.new('RGBA', rgba.size, (255, 255, 255, 255))
        white.alpha_composite(rgba)
        im = white.convert('RGB')
    else:
        im = im.convert('RGB')
    target_w = max(1, int(PHOTO_W_CM * 180))
    target_h = max(1, int(BODY_H_CM * 180))
    fitted = ImageOps.contain(im, (target_w, target_h), method=Image.Resampling.LANCZOS)
    canvas_img = Image.new('RGB', (target_w, target_h), 'white')
    px = (target_w - fitted.width) // 2
    py = (target_h - fitted.height) // 2
    canvas_img.paste(fitted, (px, py))
    bio = io.BytesIO()
    canvas_img.save(bio, format='JPEG', quality=94)
    bio.seek(0)
    return bio


def wrap_pdf_text(text, font_name, font_size, max_width):
    words = str(text).split()
    lines, current = [], ''
    for word in words:
        trial = word if not current else current + ' ' + word
        if pdfmetrics.stringWidth(trial, font_name, font_size) <= max_width:
            current = trial
        else:
            if current:
                lines.append(current)
            current = word
    if current:
        lines.append(current)
    return lines or ['']


def make_pdf(data, out):
    regular, bold = register_font()
    page_w, page_h = PAGE_W_CM*cm, PAGE_H_CM*cm
    c = canvas.Canvas(str(out), pagesize=(page_w, page_h))
    cardw, cardh = CARD_W_CM*cm, CARD_H_CM*cm
    gapx, gapy = GAP_X_CM*cm, GAP_Y_CM*cm
    left, top = LEFT_CM*cm, TOP_CM*cm
    photo_w = PHOTO_W_CM*cm
    header_h = HEADER_H_CM*cm
    body_h = BODY_H_CM*cm
    students = data['students']

    for idx, student in enumerate(students):
        pos = idx % 8
        col, row = pos % 2, pos // 2
        x = left + col*(cardw+gapx)
        y = page_h - top - cardh - row*(cardh+gapy)

        # Khung ngoài, đường ngang tiêu đề và đường dọc chia ảnh/nội dung.
        c.setStrokeColorRGB(0, 0, 0)
        c.setLineWidth(0.65)
        c.rect(x, y, cardw, cardh)
        c.line(x, y+cardh-header_h, x+cardw, y+cardh-header_h)
        c.line(x+photo_w, y, x+photo_w, y+body_h)

        c.setFillColorRGB(0, 0, 0)
        c.setFont(regular, 10)
        c.drawCentredString(x+cardw/2, y+cardh-0.48*cm, data['center'].strip())
        c.drawCentredString(x+cardw/2, y+cardh-0.96*cm, 'NGUYỄN TRÌNH')

        photo_path = student.get('photo')
        if photo_path and Path(photo_path).exists():
            try:
                photo_bio = prepare_photo(photo_path)
                from reportlab.lib.utils import ImageReader
                c.drawImage(
                    ImageReader(photo_bio),
                    x+0.02*cm, y+0.02*cm,
                    width=photo_w-0.04*cm, height=body_h-0.04*cm,
                    preserveAspectRatio=True, anchor='c'
                )
            except Exception as exc:
                raise RuntimeError(f'Không xử lý được ảnh của học viên {student["name"]}: {exc}')

        tx = x+photo_w+0.10*cm
        tw = cardw-photo_w-0.20*cm
        center_x = tx+tw/2
        name = student['name'].strip().upper()
        class_text = 'TẬP LÁI XE HẠNG: ' + data['class_label'].strip().upper()

        font_size = 14
        name_lines = wrap_pdf_text(name, bold, font_size, tw)
        while len(name_lines) > 2 and font_size > 10:
            font_size -= 0.5
            name_lines = wrap_pdf_text(name, bold, font_size, tw)

        blocks = [('HỌC VIÊN TẬP LÁI XE', 14, 0.62*cm)]
        blocks.extend((line, font_size, 0) for line in name_lines)
        blocks.append((class_text, 12, 0))
        leading = 0.52*cm
        total_h = (len(blocks)-1)*leading
        baseline = y + (body_h + total_h)/2 - 0.10*cm

        for line_idx, (line, size, _) in enumerate(blocks):
            c.setFont(bold, size)
            c.drawCentredString(center_x, baseline-line_idx*leading, line)

        if pos == 7 or idx == len(students)-1:
            c.showPage()
    c.save()


def _set_cell_border(cell, **kwargs):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    borders = tcPr.first_child_found_in('w:tcBorders')
    if borders is None:
        borders = OxmlElement('w:tcBorders')
        tcPr.append(borders)
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        if edge in kwargs:
            tag = 'w:{}'.format(edge)
            element = borders.find(qn(tag))
            if element is None:
                element = OxmlElement(tag)
                borders.append(element)
            for key in ['val', 'sz', 'space', 'color']:
                if key in kwargs[edge]:
                    element.set(qn('w:'+key), str(kwargs[edge][key]))

def _set_cell_margins(cell, top=0, start=0, bottom=0, end=0):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = tcPr.first_child_found_in('w:tcMar')
    if tcMar is None:
        tcMar = OxmlElement('w:tcMar')
        tcPr.append(tcMar)
    for m, v in [('top', top), ('start', start), ('bottom', bottom), ('end', end)]:
        node = tcMar.find(qn('w:'+m))
        if node is None:
            node = OxmlElement('w:'+m)
            tcMar.append(node)
        node.set(qn('w:w'), str(v))
        node.set(qn('w:type'), 'dxa')

def _set_run_font(run, name='Times New Roman', size=12, bold=False):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.rFonts
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    for attr in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
        rFonts.set(qn('w:'+attr), name)

def make_docx(data, out):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(PAGE_W_CM)
    sec.page_height = Cm(PAGE_H_CM)
    sec.top_margin = Cm(TOP_CM)
    sec.bottom_margin = Cm(1.0)
    sec.left_margin = Cm(LEFT_CM)
    sec.right_margin = Cm(1.0)
    sec.header_distance = Cm(0.3)
    sec.footer_distance = Cm(0.3)

    students = data['students']
    for start in range(0, len(students), 8):
        chunk = students[start:start+8]
        grid = doc.add_table(rows=4, cols=2)
        grid.alignment = WD_TABLE_ALIGNMENT.CENTER
        grid.autofit = False

        for row in grid.rows:
            row.height = Cm(CARD_H_CM)
            row.height_rule = 2  # EXACT
            for cell in row.cells:
                cell.width = Cm(CARD_W_CM)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                _set_cell_margins(cell, top=0, start=0, bottom=0, end=0)
                _set_cell_border(
                    cell,
                    top={'val':'single','sz':'8','color':'000000'},
                    bottom={'val':'single','sz':'8','color':'000000'},
                    left={'val':'single','sz':'8','color':'000000'},
                    right={'val':'single','sz':'8','color':'000000'}
                )

        for j, student in enumerate(chunk):
            cell = grid.cell(j//2, j%2)
            cell.text = ''
            cell.width = Cm(CARD_W_CM)
            _set_cell_margins(cell, top=0, start=0, bottom=0, end=0)

            # Header row text with real paragraph break (not literal backslash-n).
            head = cell.paragraphs[0]
            head.alignment = WD_ALIGN_PARAGRAPH.CENTER
            head.paragraph_format.space_before = Pt(0)
            head.paragraph_format.space_after = Pt(0)
            head.paragraph_format.line_spacing = 1.0
            r = head.add_run(data['center'].strip())
            _set_run_font(r, size=10, bold=False)
            r.add_break()
            r2 = head.add_run('NGUYỄN TRÌNH')
            _set_run_font(r2, size=10, bold=False)
            pPr = head._p.get_or_add_pPr()
            from docx.oxml import OxmlElement
            from docx.oxml.ns import qn
            pBdr = OxmlElement('w:pBdr')
            bottom = OxmlElement('w:bottom')
            bottom.set(qn('w:val'), 'single')
            bottom.set(qn('w:sz'), '8')
            bottom.set(qn('w:space'), '3')
            bottom.set(qn('w:color'), '000000')
            pBdr.append(bottom)
            pPr.append(pBdr)

            nested = cell.add_table(rows=1, cols=2)
            nested.autofit = False
            nested.alignment = WD_TABLE_ALIGNMENT.CENTER
            nested.columns[0].width = Cm(PHOTO_W_CM)
            nested.columns[1].width = Cm(TEXT_W_CM)
            piccell = nested.cell(0,0)
            txt = nested.cell(0,1)
            piccell.width = Cm(PHOTO_W_CM)
            txt.width = Cm(TEXT_W_CM)
            piccell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            txt.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            _set_cell_margins(piccell, top=0, start=0, bottom=0, end=0)
            _set_cell_margins(txt, top=0, start=60, bottom=0, end=60)
            _set_cell_border(piccell, right={'val':'single','sz':'8','color':'000000'})
            _set_cell_border(txt, left={'val':'single','sz':'8','color':'000000'})

            piccell.text = ''
            pp = piccell.paragraphs[0]
            pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pp.paragraph_format.space_before = Pt(0)
            pp.paragraph_format.space_after = Pt(0)
            photo = student.get('photo')
            if photo and Path(photo).exists():
                photo_bio = prepare_photo(photo)
                pp.add_run().add_picture(photo_bio, width=Cm(PHOTO_W_CM-0.04), height=Cm(BODY_H_CM-0.04))
            else:
                rr = pp.add_run('CHƯA CÓ ẢNH')
                _set_run_font(rr, size=9, bold=False)

            txt.text = ''
            p = txt.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0

            r = p.add_run('HỌC VIÊN TẬP LÁI XE')
            _set_run_font(r, size=14, bold=True)
            r.add_break()
            name = student['name'].strip().upper()
            r = p.add_run(name)
            _set_run_font(r, size=14, bold=True)
            r.add_break()
            r = p.add_run('TẬP LÁI XE HẠNG: '+data['class_label'].strip().upper())
            _set_run_font(r, size=12, bold=True)

        if start+8 < len(students):
            doc.add_page_break()
    doc.save(out)

# ---------------- STREAMLIT USER INTERFACE ----------------
import streamlit as st

st.set_page_config(page_title='Tạo thẻ học viên Nguyễn Trình', page_icon='🪪', layout='wide')
st.title('🪪 TẠO THẺ HỌC VIÊN – NGUYỄN TRÌNH')
st.caption('Mẫu gốc CE K16 • Giữ tỷ lệ ảnh • Ghép ảnh theo tên • Xuất Word/PDF')

with st.sidebar:
    st.header('Hướng dẫn nhanh')
    st.markdown("1. Tải Excel danh sách học viên.\\n2. Tải ZIP ảnh hoặc chọn nhiều ảnh.\\n3. Kiểm tra ảnh ghép.\\n4. Xuất PDF hoặc Word.")
    st.warning('Hãy tải file kết quả về máy sau khi tạo. Phiên làm việc không phải nơi lưu hồ sơ lâu dài.')

if 'card_job' not in st.session_state:
    st.session_state.card_job = None

st.subheader('1. Tải dữ liệu đầu vào')
excel_file = st.file_uploader('Danh sách học viên Excel (.xlsx)', type=['xlsx'])
col_a, col_b = st.columns(2)
with col_a:
    zip_file = st.file_uploader('Ảnh học viên dạng ZIP (khuyến nghị)', type=['zip'])
with col_b:
    image_files = st.file_uploader('Hoặc chọn nhiều ảnh JPG / PNG / WEBP',
                                   type=['jpg','jpeg','png','webp'], accept_multiple_files=True)

if st.button('ĐỌC DANH SÁCH VÀ GHÉP ẢNH', type='primary', use_container_width=True):
    if not excel_file:
        st.error('Bạn cần tải file Excel danh sách học viên.')
    else:
        job = Path(tempfile.mkdtemp(prefix='streamlit_cards_', dir=str(BASE)))
        uploads = job/'uploads'
        photos = job/'photos'
        uploads.mkdir(); photos.mkdir()
        try:
            xlsx_path = uploads/secure_filename(excel_file.name)
            xlsx_path.write_bytes(excel_file.getvalue())
            students, default_class = read_students(xlsx_path)
            xlsx_path.unlink(missing_ok=True)
            paths = []
            if zip_file:
                zip_path = uploads/secure_filename(zip_file.name)
                zip_path.write_bytes(zip_file.getvalue())
                paths.extend(extract_images(zip_path, photos))
                zip_path.unlink(missing_ok=True)
            for uploaded in image_files or []:
                if Path(uploaded.name).suffix.lower() in ALLOWED_IMAGES:
                    target = photos/secure_filename(uploaded.name)
                    target.write_bytes(uploaded.getvalue())
                    paths.append(target)
            students, unmatched = match_photos(students, paths)
            data = {
                'students': students,
                'unmatched': [str(p) for p in unmatched],
                'class_label': default_class or 'CE',
                'center': 'TRUNG TÂM GDNN VÀ SHLX'
            }
            st.session_state.card_job = {'dir': str(job), 'data': data}
            st.success(f'Đã đọc {len(students)} học viên và nhận {len(paths)} ảnh.')
        except Exception as exc:
            shutil.rmtree(job, ignore_errors=True)
            st.error(f'Không xử lý được dữ liệu: {exc}')

job_state = st.session_state.card_job
if job_state:
    job_dir = Path(job_state['dir'])
    data = job_state['data']
    photos_dir = job_dir/'photos'
    photo_paths = sorted([p for p in photos_dir.iterdir() if p.suffix.lower() in ALLOWED_IMAGES])
    photo_options = ['(Không chọn ảnh)'] + [str(p) for p in photo_paths]

    st.divider()
    st.subheader('2. Kiểm tra và xác nhận ghép ảnh')
    c1, c2 = st.columns(2)
    with c1:
        data['class_label'] = st.text_input('Khóa / hạng hiển thị trên thẻ', value=data.get('class_label','CE'))
    with c2:
        data['center'] = st.text_input('Tên trung tâm', value=data.get('center','TRUNG TÂM GDNN VÀ SHLX'))

    missing = 0
    for i, student in enumerate(data['students']):
        current = student.get('photo') or ''
        current = str(Path(current)) if current else ''
        try:
            default_index = photo_options.index(current)
        except ValueError:
            default_index = 0
        left, middle, right = st.columns([0.6, 2.4, 4])
        with left:
            st.write(f"**{student['stt']}**")
        with middle:
            st.write(student['name'])
        with right:
            chosen = st.selectbox('Ảnh học viên', photo_options, index=default_index,
                                  key=f'photo_select_{i}', label_visibility='collapsed',
                                  format_func=lambda value: '(Không chọn ảnh)' if value == '(Không chọn ảnh)' else Path(value).name)
            student['photo'] = None if chosen == '(Không chọn ảnh)' else chosen
        if not student.get('photo'):
            missing += 1

    if data.get('unmatched'):
        with st.expander(f"Ảnh chưa ghép tự động ({len(data['unmatched'])})"):
            st.write(', '.join(Path(p).name for p in data['unmatched']))
    st.info(f"Tổng học viên: {len(data['students'])} • Chưa có ảnh: {missing}")
    if missing:
        st.warning('Còn học viên chưa có ảnh. Hãy kiểm tra và chọn đúng ảnh trước khi in.')

    st.divider()
    st.subheader('3. Xuất thẻ theo mẫu CE K16')
    pdf_path = job_dir/'the_hoc_vien_CE_K16.pdf'
    docx_path = job_dir/'the_hoc_vien_CE_K16.docx'
    out1, out2 = st.columns(2)
    with out1:
        if st.button('TẠO PDF A4', use_container_width=True):
            try:
                make_pdf(data, pdf_path)
                st.session_state.pdf_ready = True
            except Exception as exc:
                st.error(f'Lỗi tạo PDF: {exc}')
        if st.session_state.get('pdf_ready') and pdf_path.exists():
            st.download_button('⬇️ TẢI PDF ĐỂ IN', pdf_path.read_bytes(),
                               file_name=pdf_path.name, mime='application/pdf',
                               use_container_width=True)
    with out2:
        if st.button('TẠO WORD', use_container_width=True):
            try:
                make_docx(data, docx_path)
                st.session_state.docx_ready = True
            except Exception as exc:
                st.error(f'Lỗi tạo Word: {exc}')
        if st.session_state.get('docx_ready') and docx_path.exists():
            st.download_button('⬇️ TẢI FILE WORD', docx_path.read_bytes(),
                               file_name=docx_path.name,
                               mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                               use_container_width=True)
    st.caption('In PDF trên giấy A4, chọn Actual Size / 100%, tắt Fit to page. Kích thước tham chiếu CE K16: 9,7 × 6,25 cm/thẻ.')

