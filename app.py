import os, re, io, zipfile, tempfile, shutil, unicodedata
from pathlib import Path
from flask import Flask, render_template, request, redirect, url_for, session, send_file, flash
from werkzeug.utils import secure_filename
from openpyxl import load_workbook
from PIL import Image, ImageOps
import rarfile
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
app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'change-this-secret-key')
app.config['MAX_CONTENT_LENGTH'] = 80 * 1024 * 1024
ALLOWED_IMAGES = {'.jpg', '.jpeg', '.png', '.webp'}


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
    elif ext == '.rar':
        rf = rarfile.RarFile(archive_path)
        for info in rf.infolist():
            if info.isdir() or Path(info.filename).suffix.lower() not in ALLOWED_IMAGES: continue
            name = Path(info.filename).name
            target = outdir / secure_filename(name)
            with rf.open(info) as src, open(target,'wb') as dst: shutil.copyfileobj(src,dst)
    else:
        raise ValueError('Chỉ hỗ trợ ZIP hoặc RAR. Có thể tải lên nhiều ảnh cùng lúc.')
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

@app.before_request
def auth():
    password=os.environ.get('APP_PASSWORD','')
    if password and request.endpoint not in ('login','static') and not session.get('authenticated'):
        return redirect(url_for('login'))

@app.route('/login', methods=['GET','POST'])
def login():
    if request.method=='POST':
        if request.form.get('password') == os.environ.get('APP_PASSWORD',''):
            session['authenticated']=True; return redirect(url_for('index'))
        flash('Mật khẩu chưa đúng.')
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear(); return redirect(url_for('login'))

@app.route('/', methods=['GET','POST'])
def index():
    data=get_job_data()
    if request.method=='POST':
        excel=request.files.get('excel'); archive=request.files.get('archive'); images=request.files.getlist('images')
        if not excel or not excel.filename:
            flash('Vui lòng chọn file Excel danh sách học viên.'); return redirect(url_for('index'))
        job=tempfile.mkdtemp(prefix='job_',dir=BASE); session['job']=Path(job).name
        d=Path(job); uploads=d/'uploads'; uploads.mkdir()
        xp=uploads/secure_filename(excel.filename); excel.save(xp)
        try:
            students, default_class=read_students(xp)
            xp.unlink(missing_ok=True)  # Do not retain the source workbook containing CCCD/contact details.
        except Exception as e: shutil.rmtree(d,ignore_errors=True); session.pop('job',None); flash(str(e)); return redirect(url_for('index'))
        image_dir=d/'photos'; image_dir.mkdir(); paths=[]
        try:
            if archive and archive.filename:
                ap=uploads/secure_filename(archive.filename); archive.save(ap); paths += extract_images(ap,image_dir); ap.unlink(missing_ok=True)
            for f in images:
                if f and f.filename and Path(f.filename).suffix.lower() in ALLOWED_IMAGES:
                    dest=image_dir/secure_filename(f.filename); f.save(dest); paths.append(dest)
        except Exception as e:
            flash('Không đọc được gói ảnh. Với RAR cần hỗ trợ RAR5 trên máy chủ; bạn có thể thử ZIP. Chi tiết: '+str(e)); return redirect(url_for('index'))
        students, unmatched=match_photos(students,paths)
        data={'students':students,'unmatched':[str(p) for p in unmatched], 'class_label':default_class or 'CE', 'center':'TRUNG TÂM GDNN VÀ SHLX'}
        save_job_data(data); return redirect(url_for('preview'))
    return render_template('index.html',data=data)

@app.route('/preview', methods=['GET','POST'])
def preview():
    data=get_job_data()
    if not data: return redirect(url_for('index'))
    if request.method=='POST':
        data['class_label']=request.form.get('class_label','').strip() or 'CE'
        data['center']=request.form.get('center','').strip() or data['center']
        for i,st in enumerate(data['students']):
            chosen=request.form.get(f'photo_{i}','')
            if chosen:
                candidate=Path(chosen)
                if candidate.exists() and candidate.parent == get_user_dir()/'photos':
                    st['photo']=str(candidate); st['source']=candidate.name
        save_job_data(data); flash('Đã lưu thông tin và ghép ảnh.'); return redirect(url_for('preview'))
    photos=[]
    for p in (get_user_dir()/'photos').iterdir():
        if p.suffix.lower() in ALLOWED_IMAGES: photos.append({'path':str(p),'name':p.name})
    return render_template('preview.html',data=data,photos=photos)


def register_font():
    candidates=['/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf','/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf']
    if all(Path(p).exists() for p in candidates):
        pdfmetrics.registerFont(TTFont('DV',candidates[0])); pdfmetrics.registerFont(TTFont('DV-Bold',candidates[1])); return True
    return False


# Kích thước lấy theo bố cục thẻ mẫu CE K16 (A4, 2 cột x 4 hàng).
# Mỗi thẻ: rộng 9,7 cm, cao 6,25 cm; đường viền cắt bao quanh.
CARD_W_CM = 9.7
CARD_H_CM = 6.25
GAP_X_CM = 0.7
GAP_Y_CM = 0.45
LEFT_CM = 0.45
TOP_CM = 0.4

def make_pdf(data, out):
    font_ok=register_font(); regular='DV' if font_ok else 'Helvetica'; bold='DV-Bold' if font_ok else 'Helvetica-Bold'
    W,H=A4; c=canvas.Canvas(str(out),pagesize=A4)
    cardw=CARD_W_CM*cm; cardh=CARD_H_CM*cm
    gapx=GAP_X_CM*cm; gapy=GAP_Y_CM*cm
    left=LEFT_CM*cm; top=TOP_CM*cm
    students=data['students']
    for idx,st in enumerate(students):
        pos=idx%8; col=pos%2; row=pos//2
        x=left+col*(cardw+gapx)
        y=H-top-cardh-(row*(cardh+gapy))
        # Khung ngoài là đường cắt; các thẻ không co giãn theo số lượng học viên.
        c.setLineWidth(0.8); c.rect(x,y,cardw,cardh)
        header_h=1.3*cm
        c.line(x,y+cardh-header_h,x+cardw,y+cardh-header_h)
        c.setFont(regular,8.5); c.drawCentredString(x+cardw/2,y+cardh-0.42*cm,data['center'])
        c.drawCentredString(x+cardw/2,y+cardh-0.88*cm,'NGUYỄN TRÌNH')
        photo_w=3.2*cm
        c.line(x+photo_w,y,x+photo_w,y+cardh-header_h)
        if st.get('photo') and Path(st['photo']).exists():
            try:
                im=Image.open(st['photo']).convert('RGB')
                im=ImageOps.fit(im,(int(photo_w*180),int((cardh-header_h)*180)),method=Image.Resampling.LANCZOS)
                bio=io.BytesIO(); im.save(bio,format='JPEG',quality=92); bio.seek(0)
                from reportlab.lib.utils import ImageReader
                c.drawImage(ImageReader(bio),x+0.02*cm,y+0.02*cm,width=photo_w-0.04*cm,height=cardh-header_h-0.04*cm)
            except Exception:
                pass
        tx=x+photo_w+0.12*cm; tw=cardw-photo_w-0.24*cm
        mid=y+(cardh-header_h)/2
        c.setFont(bold,10); c.drawCentredString(tx+tw/2,mid+0.55*cm,'HỌC VIÊN TẬP LÁI XE')
        name=st['name'].upper(); fs=10
        while pdfmetrics.stringWidth(name,bold,fs)>tw and fs>7: fs-=0.5
        c.setFont(bold,fs); c.drawCentredString(tx+tw/2,mid+0.05*cm,name)
        c.setFont(bold,9.5); c.drawCentredString(tx+tw/2,mid-0.55*cm,'TẬP LÁI XE HẠNG: '+data['class_label'])
        if pos==7 or idx==len(students)-1:
            c.showPage()
    c.save()


def make_docx(data,out):
    doc=Document(); sec=doc.sections[0]; sec.page_width=Cm(21); sec.page_height=Cm(29.7); sec.top_margin=Cm(.4); sec.bottom_margin=Cm(2.95); sec.left_margin=Cm(.45); sec.right_margin=Cm(.45)
    students=data['students']
    for start in range(0,len(students),8):
        chunk=students[start:start+8]
        grid=doc.add_table(rows=4,cols=2); grid.alignment=WD_TABLE_ALIGNMENT.CENTER; grid.autofit=False
        for row in grid.rows:
            row.height=Cm(6.25)
            for cell in row.cells:
                cell.width=Cm(9.7); cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for j,st in enumerate(chunk):
            cell=grid.cell(j//2,j%2); cell.text=''
            head=cell.paragraphs[0]; head.alignment=WD_ALIGN_PARAGRAPH.CENTER
            rr=head.add_run(data['center']+'\nNGUYỄN TRÌNH'); rr.font.name='Times New Roman'; rr.font.size=Pt(9)
            nested=cell.add_table(rows=1,cols=2); nested.autofit=False
            nested.columns[0].width=Cm(3.2); nested.columns[1].width=Cm(6.25)
            piccell=nested.cell(0,0); piccell.width=Cm(3.2); piccell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if st.get('photo') and Path(st['photo']).exists():
                pp=piccell.paragraphs[0]; pp.alignment=WD_ALIGN_PARAGRAPH.CENTER
                try: pp.add_run().add_picture(st['photo'],width=Cm(3.0),height=Cm(4.9))
                except Exception: pp.add_run('ẢNH')
            else:
                piccell.text='CHƯA CÓ ẢNH'
            txt=nested.cell(0,1); txt.width=Cm(6.25); txt.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER; txt.text=''
            p=txt.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            for textval,size in [('HỌC VIÊN TẬP LÁI XE\n',12),(st['name'].upper()+'\n',12),('TẬP LÁI XE HẠNG: '+data['class_label'],11)]:
                r=p.add_run(textval); r.bold=True; r.font.name='Times New Roman'; r.font.size=Pt(size)
        if start+8<len(students): doc.add_page_break()
    doc.save(out)

@app.route('/download/<fmt>')
def download(fmt):
    data=get_job_data()
    if not data: return redirect(url_for('index'))
    out=get_user_dir()/('the_hoc_vien.'+('pdf' if fmt=='pdf' else 'docx'))
    if fmt=='pdf': make_pdf(data,out); mimetype='application/pdf'
    elif fmt=='docx': make_docx(data,out); mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    else: return 'Định dạng không hỗ trợ',400
    return send_file(out,as_attachment=True,download_name=out.name,mimetype=mimetype)

@app.route('/photo')
def photo():
    p=request.args.get('path','')
    root=(get_user_dir()/'photos').resolve() if get_user_dir() else None
    target=Path(p).resolve()
    if not root or root not in target.parents or not target.is_file(): return 'Không tìm thấy ảnh',404
    return send_file(target)



# ---------------- STREAMLIT USER INTERFACE ----------------
import streamlit as st

st.set_page_config(page_title='Tạo thẻ học viên Nguyễn Trình', page_icon='🪪', layout='wide')
st.title('🪪 TẠO THẺ HỌC VIÊN – NGUYỄN TRÌNH')
st.caption('Mẫu thẻ CE K16 • Ghép ảnh theo tên • Kiểm tra trước khi xuất • In A4')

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
                                  key=f'photo_select_{i}', label_visibility='collapsed')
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

