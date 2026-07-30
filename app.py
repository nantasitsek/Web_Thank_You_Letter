from flask import Flask, render_template, request, redirect, url_for, send_file, jsonify, session
import sqlite3
import pandas as pd
import os
from datetime import datetime
import zipfile
from io import BytesIO
from PyPDF2 import PdfMerger
import fitz  # PyMuPDF สำหรับประทับลายเซ็น
import base64
import threading
import time
import re
from docxtpl import DocxTemplate
from docx2pdf import convert
import pythoncom
from werkzeug.utils import secure_filename
import shutil
import smtplib
import tempfile
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication

# ==========================================
# 🌟 ตั้งค่า Google API (แบบ OAuth 2.0 ใช้พื้นที่ 2TB)
# ==========================================
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials as OAuthCreds
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload

app = Flask(__name__)
app.secret_key = 'tulib-secret-key-super-safe' 

PDF_FOLDER = os.path.abspath('static/pdfs')
DOCX_FOLDER = os.path.abspath('static/docx_temp') 
SIGNATURE_FOLDER = os.path.abspath('static/signatures') # 🌟 โฟลเดอร์เก็บลายเซ็นถาวร

os.makedirs(PDF_FOLDER, exist_ok=True)
os.makedirs(DOCX_FOLDER, exist_ok=True)
os.makedirs(SIGNATURE_FOLDER, exist_ok=True) # 🌟 สร้างโฟลเดอร์ลายเซ็น

DRIVE_FOLDER_ID = "1bd-wIr_C9HR8SRCLKHN9moGXCQ8sZUVl"
SHEETS_ID = "1ycD8H0Y63cNCmk_6cmIdDNfxvp7xrBnnmkBKfRkeCWg"
SHEETS_RANGE = "Sheet1!A:P" 
SCOPES = ['https://www.googleapis.com/auth/drive', 'https://www.googleapis.com/auth/spreadsheets']

creds = None
try:
    if os.path.exists('token.json'):
        creds = OAuthCreds.from_authorized_user_file('token.json', SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file('client_secret.json', SCOPES)
            creds = flow.run_local_server(port=0) 
        
        with open('token.json', 'w') as token:
            token.write(creds.to_json())

    drive_service = build('drive', 'v3', credentials=creds)
    sheets_service = build('sheets', 'v4', credentials=creds)
except Exception as e:
    print(f"⚠️ ไม่สามารถเชื่อมต่อ Google API ได้: {e}")
# ==========================================

def init_db():
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS history 
                 (id INTEGER PRIMARY KEY AUTOINCREMENT, doc_no TEXT, date TEXT, 
                  name TEXT, pronoun TEXT, title TEXT, qt INTEGER, nc TEXT, 
                  file_name TEXT, drive_link TEXT, branch TEXT, status TEXT, signed_file TEXT)''')
                  
    try:
        c.execute("ALTER TABLE history ADD COLUMN address TEXT")
        c.execute("ALTER TABLE history ADD COLUMN phone TEXT")
        c.execute("ALTER TABLE history ADD COLUMN email TEXT")
    except sqlite3.OperationalError:
        pass 
                  
    c.execute('''CREATE TABLE IF NOT EXISTS users 
                 (id INTEGER PRIMARY KEY AUTOINCREMENT, 
                  username TEXT UNIQUE, 
                  password TEXT, 
                  role TEXT,
                  display_name TEXT,
                  branch TEXT)''')
                  
    c.execute("SELECT COUNT(*) FROM users")
    if c.fetchone()[0] == 0:
        users_data = [
            ('admin', '1234', 'admin', 'เจ้าหน้าที่ (Admin)', 'All'),
            ('pridi', '5678', 'signer', 'หัวหน้าหอสมุดปรีดีฯ', 'Pridi'),
            ('puay', '5678', 'signer', 'หัวหน้าหอสมุดป๋วยฯ', 'Puay'),
            ('law', '5678', 'signer', 'หัวหน้าห้องสมุดสัญญาฯ', 'Law'),
            ('business', '5678', 'signer', 'หัวหน้าห้องสมุดสังเวียนฯ', 'Business'),
            ('political', '5678', 'signer', 'หัวหน้าห้องสมุดดิเรกฯ', 'Political'),
            ('jc', '5678', 'signer', 'หัวหน้าห้องสมุดวารสารศาสตร์', 'JC'),
            ('economic', '5678', 'signer', 'หัวหน้าห้องสมุดป๋วยฯ (เศรษฐศาสตร์)', 'Economic'),
            ('medicine', '5678', 'signer', 'หัวหน้าห้องสมุดนงเยาว์ฯ', 'Medicine'),
            ('lampang', '5678', 'signer', 'หัวหน้าห้องสมุดบุญชูฯ', 'Lampang'),
            ('pattaya', '5678', 'signer', 'หัวหน้าห้องสมุดพัทยา', 'Pattaya'),
            ('public', '5678', 'signer', 'หัวหน้าห้องสมุดประชาชน', 'Public')
        ]
        c.executemany("INSERT INTO users (username, password, role, display_name, branch) VALUES (?, ?, ?, ?, ?)", users_data)

    c.execute("UPDATE users SET username='pridi' WHERE username='boss_pridi'")
    c.execute("UPDATE users SET username='puay' WHERE username='boss_puay'")
    c.execute("UPDATE users SET username='law' WHERE username='boss_law'")
    c.execute("UPDATE users SET username='business' WHERE username='boss_business'")
    c.execute("UPDATE users SET username='political' WHERE username='boss_political'")
    c.execute("UPDATE users SET username='jc' WHERE username='boss_jc'")
    c.execute("UPDATE users SET username='economic' WHERE username='boss_economic'")
    c.execute("UPDATE users SET username='medicine' WHERE username='boss_medicine'")
    c.execute("UPDATE users SET username='lampang' WHERE username='boss_lampang'")
    c.execute("UPDATE users SET username='pattaya' WHERE username='boss_pattaya'")
    c.execute("UPDATE users SET username='public' WHERE username='boss_public'")
        
    conn.commit()
    conn.close()

init_db()

def convert_to_pdf_background(docx_path, pdf_path):
    try:
        pythoncom.CoInitialize() 
        convert(docx_path, pdf_path)
    except Exception as e:
        print(f"เกิดข้อผิดพลาดในการแปลง PDF: {e}")
    finally:
        pythoncom.CoUninitialize()

def get_thai_date(date_str):
    thai_months = ["", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"]
    try:
        dt = datetime.strptime(date_str, '%Y-%m-%d')
        return f"{dt.day} {thai_months[dt.month]} {dt.year + 543}"
    except:
        return date_str
app.jinja_env.filters['thai_date'] = get_thai_date

def get_eng_date(date_str):
    eng_months = ["", "January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
    try:
        dt = datetime.strptime(date_str, '%Y-%m-%d')
        return f"{dt.day} {eng_months[dt.month]}, {dt.year}"
    except:
        return date_str

@app.route('/')
def index():
    if 'role' in session:
        if session['role'] == 'admin':
            return redirect(url_for('history'))
        else:
            return redirect(url_for('signer_portal'))
    return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        
        conn = sqlite3.connect('database.db')
        c = conn.cursor()
        c.execute("SELECT * FROM users WHERE username=? AND password=?", (username, password))
        user = c.fetchone()
        conn.close()
        
        if user:
            session['user_id'] = user[0]
            session['username'] = user[1]
            session['role'] = user[3]
            session['display_name'] = user[4]
            session['branch'] = user[5] 
            
            return redirect(url_for('index'))
        else:
            return render_template('login.html', error="ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง!")
            
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

#อัพเดทเลขที่อว.
@app.route('/update_doc_no/<int:record_id>', methods=['POST'])
def update_doc_no(record_id):
    if session.get('role') != 'admin': 
        return redirect(url_for('login'))
    #ใส่เลขที่อว.    
    new_doc_no = request.form.get('new_doc_no', '').strip()
    # 🌟 1. ดึงวันที่ปัจจุบันของระบบอัตโนมัติ (รูปแบบ พ.ศ./ค.ศ. มาตรฐาน)
    from datetime import datetime
    new_date = datetime.now().strftime('%Y-%m-%d')
    # เช็คว่าต้องกรอกทั้งเลขที่และวันที่
    if not new_doc_no or not new_date:
        return redirect(url_for('history'))
        
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    
    # ดึงข้อมูลทั้งหมดของเรกคอร์ดนี้
    c.execute("SELECT date, name, branch, file_name, title, pronoun, qt, nc FROM history WHERE id = ?", (record_id,))
    record = c.fetchone()
    
    if record:
        old_date_val, name, branch, old_pdf_name, title_raw, pronoun, qt_val, nc_val = record
        
        c.execute("UPDATE history SET doc_no = ?, date = ?, status = 'Unsigned', signed_file = '' WHERE id = ?", 
                  (new_doc_no, new_date, record_id))
        conn.commit()
        
        # 3. ตั้งชื่อไฟล์ใหม่ตามเลขที่
        safe_doc_no = new_doc_no.replace('/', '_').replace('\\', '_')
        filename_base = f"{safe_doc_no}_{name.replace(' ', '_')}"
        docx_filename = f"{filename_base}.docx"
        pdf_filename = f"{filename_base}.pdf"
        
        docx_path = os.path.join(DOCX_FOLDER, docx_filename)
        pdf_path = os.path.join(PDF_FOLDER, pdf_filename)
        
        if re.search(r'[\u0E00-\u0E7F]', name):
            language = 'Thai'
            formatted_date = get_thai_date(new_date) 
        else:
            language = 'Eng'
            formatted_date = get_eng_date(new_date)  
            
        template_name = f"{branch}{language}.docx"
        template_path = os.path.join("docx_templates", template_name)
        
        if os.path.exists(template_path):
            doc = DocxTemplate(template_path)
            
            # จัดการรายการหนังสือ
            books_list = []
            if title_raw:
                book_lines = [line.strip() for line in title_raw.replace('\r', '').split('\n') if line.strip()]
                if len(book_lines) == 1 and ',' in book_lines[0]:
                    book_lines = [b.strip() for b in book_lines[0].split(',') if b.strip()]
                
                for i, line in enumerate(book_lines):
                    clean_title = re.sub(r'^\d+\.\s*', '', line)
                    books_list.append({
                        'index': i + 1, 
                        'title': clean_title, 
                        'qt': qt_val if qt_val else 1, 
                        'nc': nc_val if nc_val else 'เล่ม'
                    })
            
            if not books_list:
                books_list = [{'index': 1, 'title': title_raw if title_raw else 'เอกสารบริจาค', 'qt': 1, 'nc': 'เล่ม'}]

            context = {
                'doc_no': new_doc_no,
                'date': formatted_date, 
                'pronoun': pronoun, 
                'name': name,
                'books': books_list
            }
            
            doc.render(context)
            doc.save(docx_path)
            
            pdf_thread = threading.Thread(target=convert_to_pdf_background, args=(docx_path, pdf_path))
            pdf_thread.start()
            
            c.execute("UPDATE history SET file_name = ? WHERE id = ?", (pdf_filename, record_id))
            conn.commit()
            
            if old_pdf_name and old_pdf_name != pdf_filename:
                old_pdf_path = os.path.join(PDF_FOLDER, old_pdf_name)
                old_docx_path = os.path.join(DOCX_FOLDER, old_pdf_name.replace('.pdf', '.docx'))
                if os.path.exists(old_pdf_path): os.remove(old_pdf_path)
                if os.path.exists(old_docx_path): os.remove(old_docx_path)

    conn.close()
    return redirect(url_for('history'))

@app.route('/create', methods=['GET', 'POST'])
def create_letter():
    if session.get('role') != 'admin': return redirect(url_for('login'))
    
    if request.method == 'POST':
        data = request.form
        
        doc_no = data.get('doc_no', '').strip()
        if not doc_no:
            doc_no = "Draft"
            
        name = data['name']
        
        address = data.get('address', '')
        phone = data.get('phone', '')
        email = data.get('email', '')
        
        pronoun_type = data.get('pronoun_type')
        if pronoun_type == 'ท่าน':
            final_pronoun = "ท่าน"
        else:
            final_pronoun = data.get('pronoun_custom', '').strip() + " "
        
        branch = data.get('branch')
        language = data.get('language')
        selected_template = f"{branch}{language}.docx"
        
        if language == 'Eng':
            formatted_date = get_eng_date(data['date'])
        else:
            formatted_date = get_thai_date(data['date'])
            
        template_path = os.path.join('docx_templates', selected_template)
        
        if not os.path.exists(template_path):
            return f"ระบบไม่พบไฟล์แทมเพลตที่ชื่อ: {selected_template}", 400
        
        safe_doc_no = doc_no.replace('/', '_').replace('\\', '_')
        base_filename = f"{safe_doc_no}_{name.replace(' ', '_')}"
        docx_path = os.path.join(DOCX_FOLDER, f"{base_filename}.docx")
        pdf_path = os.path.join(PDF_FOLDER, f"{base_filename}.pdf")
        
        doc = DocxTemplate(template_path)
        
        titles = request.form.getlist('title[]')
        qts = request.form.getlist('qt[]')
        ncs = request.form.getlist('nc[]')
        
        books_list = []
        for i in range(len(titles)):
            if titles[i].strip():
                clean_title = titles[i].replace('\n', ' ').replace('\r', '')
                books_list.append({'index': i + 1, 'title': clean_title, 'qt': qts[i], 'nc': ncs[i]})

        display_doc_no = "" if doc_no == "Draft" else doc_no

        context = {
            'doc_no': display_doc_no, 
            'date': formatted_date, 
            'pronoun': final_pronoun, 
            'name': name,
            'books': books_list
        }
        
        doc.render(context)
        doc.save(docx_path)
        
        pdf_thread = threading.Thread(target=convert_to_pdf_background, args=(docx_path, pdf_path))
        pdf_thread.start()
        drive_link = ""
        
        db_titles = ", ".join(titles)
        db_qt_total = sum([int(q) for q in qts if q.isdigit()])
        db_nc = ncs[0] if ncs else ""

        conn = sqlite3.connect('database.db')
        c = conn.cursor()
        
        saved_doc_no = "" if doc_no == "Draft" else doc_no

        c.execute('''INSERT INTO history (doc_no, date, name, pronoun, title, qt, nc, file_name, drive_link, branch, status, signed_file, address, phone, email)
                     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)''', 
                  (saved_doc_no, data['date'], name, final_pronoun, db_titles, db_qt_total, db_nc, f"{base_filename}.pdf", drive_link, branch, 'Draft', '', address, phone, email))
        conn.commit()
        conn.close()
        
        return redirect(url_for('history'))
        
    return render_template('create.html')

@app.route('/history', methods=['GET'])
def history():
    if session.get('role') != 'admin': return redirect(url_for('login'))
    
    search = request.args.get('search', '')
    branch_filter = request.args.get('branch', '')
    
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    
    query = "SELECT * FROM history WHERE 1=1"
    params = []
    
    if search:
        query += " AND doc_no LIKE ?"
        params.append('%'+search+'%')
        
    if branch_filter:
        query += " AND branch = ?"
        params.append(branch_filter)
        
    query += " ORDER BY date ASC, id ASC"
    
    c.execute(query, tuple(params))
    records = c.fetchall()
    conn.close()
    
    return render_template('history.html', records=records, current_branch=branch_filter)

@app.route('/upload_excel', methods=['GET', 'POST'])
def upload_excel():
    if session.get('role') != 'admin': 
        return redirect(url_for('login'))

    if request.method == 'POST':
        selected_branch = request.form.get('branch')
        excel_file = request.files.get('excel_file')
        
        if excel_file and (excel_file.filename.endswith('.xlsx') or excel_file.filename.endswith('.xls')):
            try:
                xls = pd.ExcelFile(excel_file)
                sheet_name = xls.sheet_names[-1]
                df = pd.read_excel(xls, sheet_name=sheet_name)
                
                conn = sqlite3.connect('database.db')
                c = conn.cursor()
                count_success = 0
                
                thai_months = ["", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"]
                
                for index, row in df.iterrows():
                    raw_doc_no = row.get('เลขที่\n(doc_no)')
                    if pd.isna(raw_doc_no):
                        continue
                        
                    doc_no = str(raw_doc_no).strip()
                    if doc_no.lower() in ['nan', 'nat', 'none', '']:
                        continue
                        
                    if doc_no.endswith('.0'):
                        doc_no = doc_no[:-2]
                        
                    raw_date = row.get('วันที่ \n(date month year)')
                    db_date = ''
                    word_date = ''
                    
                    if pd.notna(raw_date):
                        try:
                            year = raw_date.year
                            month = raw_date.month
                            day = raw_date.day
                            
                            if year > 2500:
                                thai_year = year
                                ce_year = year - 543
                            else:
                                thai_year = year + 543
                                ce_year = year
                                
                            db_date = f"{ce_year:04d}-{month:02d}-{day:02d}"
                            word_date = f"{day} {thai_months[month]} {thai_year}"
                            
                        except AttributeError:
                            date_str = str(raw_date).strip()
                            try:
                                parts = date_str.split()
                                if len(parts) >= 3:
                                    day = int(parts[0])
                                    month = thai_months.index(parts[1])
                                    year = int(parts[2])
                                    
                                    if year > 2500:
                                        ce_year = year - 543
                                        thai_year = year
                                    else:
                                        ce_year = year
                                        thai_year = year + 543
                                        
                                    db_date = f"{ce_year:04d}-{month:02d}-{day:02d}"
                                    word_date = f"{day} {thai_months[month]} {thai_year}"
                                else:
                                    db_date = date_str
                                    word_date = date_str
                            except ValueError:
                                db_date = date_str
                                word_date = date_str
                    
                    pronoun = str(row.get('สรรพนาม\n(pronoun)', '')).strip()
                    name = str(row.get('ชื่อ สกุล\n(name)', '')).strip()
                    
                    raw_address = str(row.get('ที่อยู่\n(address)', '')).strip()
                    address = raw_address if raw_address.lower() not in ['nan', 'nat', 'none', ''] else ''
                    
                    raw_email = str(row.get('อีเมล\n(email)', '')).strip()
                    email = raw_email if raw_email.lower() not in ['nan', 'nat', 'none', ''] else ''
                    
                    raw_tel = str(row.get('เบอร์โทร\n(tel)', '')).strip()
                    phone = raw_tel if raw_tel.lower() not in ['nan', 'nat', 'none', ''] else ''
                    
                    title_raw = str(row.get('ชื่อหนังสือ\n(title)', '')).strip()
                    qt = str(row.get('จำนวนเล่ม\n(qt)', '')).strip()
                    if qt.endswith('.0'): qt = qt[:-2]
                    if qt.lower() in ['nan', 'nat', 'none', '']: qt = '1'
                        
                    nc = str(row.get('ลักษณะนาม\n(nc)', '')).strip()
                    if nc.lower() in ['nan', 'nat', 'none', '']: nc = 'เล่ม'
                    
                    books_data = []
                    book_lines = [line.strip() for line in title_raw.split('\n') if line.strip()]
                    
                    if not book_lines:
                        book_lines = ["(ไม่ระบุชื่อหนังสือ)"]

                    for i, line in enumerate(book_lines):
                        clean_title = re.sub(r'^\d+\.\s*', '', line)
                        books_data.append({
                            'index': i + 1,
                            'title': clean_title,
                            'qt': qt, 
                            'nc': nc
                        })
                    
                    if re.search(r'[\u0E00-\u0E7F]', name):
                        language = 'Thai'
                    else:
                        language = 'Eng'
                    
                    template_name = f"{selected_branch}{language}.docx"
                    template_filename = os.path.join("docx_templates", template_name)
                    
                    timestamp = int(time.time()) + count_success
                    safe_doc_no = doc_no.replace('/', '_').replace('\\', '_')
                    filename_base = f"AutoExcel_{safe_doc_no}_{timestamp}"
                    docx_filename = f"{filename_base}.docx"
                    pdf_filename = f"{filename_base}.pdf"
                    
                    docx_path = os.path.join(DOCX_FOLDER, docx_filename)
                    pdf_path = os.path.join(PDF_FOLDER, pdf_filename)
                    
                    if not os.path.exists(template_filename):
                        print(f"⚠️ ไม่พบไฟล์เทมเพลต: {template_filename} สำหรับเอกสาร {doc_no}")
                        continue 
                    
                    doc = DocxTemplate(template_filename)
                    context = {
                        'doc_no': doc_no,
                        'date': word_date,
                        'pronoun': pronoun,
                        'name': name,
                        'books': books_data
                    }
                    doc.render(context)
                    doc.save(docx_path)
                    
                    try:
                        pythoncom.CoInitialize()
                        convert(docx_path, pdf_path)
                    except Exception as e:
                        print(f"Error converting PDF for {doc_no}: {e}")
                        
                    c.execute("""
                        INSERT INTO history (
                            doc_no, date, name, pronoun, 
                            file_name, branch, status, address, phone, email
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (doc_no, db_date, name, pronoun, pdf_filename, selected_branch, 'Unsigned', address, phone, email))
                    
                    count_success += 1
                
                conn.commit()
                conn.close()
                
                return redirect(url_for('history'))
                
            except Exception as e:
                print(f"Error reading Excel: {e}")
                return f"เกิดข้อผิดพลาดในการประมวลผลไฟล์: {e}", 400
                
    return render_template('upload_excel.html')

@app.route('/send_to_sign/<int:record_id>')
def send_to_sign(record_id):
    if session.get('role') != 'admin': return redirect(url_for('login'))
    
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    c.execute("UPDATE history SET status='Pending' WHERE id=?", (record_id,))
    conn.commit()
    conn.close()
    return redirect(url_for('history'))

@app.route('/signer')
def signer_portal():
    if session.get('role') != 'signer': return redirect(url_for('login'))
    
    signer_branch = session.get('branch')
    username = session.get('username') # 🌟 ดึง username เพื่อไปหาลายเซ็นเดิม
    
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    c.execute("SELECT * FROM history WHERE status='Pending' AND branch=? ORDER BY id DESC", (signer_branch,))
    records = c.fetchall()
    conn.close()
    
    # 🌟 ตรวจสอบว่ามีไฟล์ลายเซ็นที่เคยบันทึกไว้หรือยัง
    saved_sig_path = os.path.join(SIGNATURE_FOLDER, f"{username}.png")
    has_saved_sig = os.path.exists(saved_sig_path)
    sig_url = f"/static/signatures/{username}.png" if has_saved_sig else None
    
    return render_template('signer.html', records=records, sig_url=sig_url)

@app.route('/download/<file_name>')
def download(file_name):
    file_path = os.path.join(PDF_FOLDER, file_name.strip())
    max_retries = 10
    
    while not os.path.exists(file_path) and max_retries > 0:
        time.sleep(1)
        max_retries -= 1
        
    if not os.path.exists(file_path):
        return "ระบบกำลังสร้างไฟล์ PDF หรือเกิดข้อผิดพลาด กรุณารอสักครู่แล้วลองรีเฟรชหน้าใหม่อีกครั้ง", 404
        
    return send_file(file_path, as_attachment=True)

@app.route('/download_word/<file_name>')
def download_word(file_name):
    docx_name = file_name.replace('.pdf', '.docx').strip()
    file_path = os.path.join(DOCX_FOLDER, docx_name)
    if not os.path.exists(file_path):
        return "ไม่พบไฟล์ Word ในระบบ", 404
    return send_file(file_path, as_attachment=True)

@app.route('/delete/<int:record_id>', methods=['POST'])
def delete_record(record_id):
    if session.get('role') != 'admin': return redirect(url_for('login'))
    
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    c.execute("SELECT file_name, signed_file FROM history WHERE id=?", (record_id,))
    record = c.fetchone()
    
    if record:
        pdf_name = record[0]
        signed_file = record[1]
        
        if pdf_name:
            docx_name = pdf_name.replace('.pdf', '.docx')
            pdf_path = os.path.join(PDF_FOLDER, pdf_name)
            docx_path = os.path.join(DOCX_FOLDER, docx_name)
            if os.path.exists(pdf_path): os.remove(pdf_path)
            if os.path.exists(docx_path): os.remove(docx_path)
            
        if signed_file:
            signed_path = os.path.join(PDF_FOLDER, signed_file)
            if os.path.exists(signed_path): os.remove(signed_path)
            
        c.execute("DELETE FROM history WHERE id=?", (record_id,))
        conn.commit()
        
    conn.close()
    return redirect(url_for('history'))

@app.route('/batch_action', methods=['POST'])
def batch_action():
    if session.get('role') != 'admin': return redirect(url_for('login'))
    selected_ids = request.form.getlist('selected_ids')
    action = request.form.get('action')
    if not selected_ids: return "กรุณาเลือกอย่างน้อย 1 รายการ", 400
    
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    placeholders = ','.join('?' * len(selected_ids))
    
    c.execute(f"SELECT id, file_name, signed_file FROM history WHERE id IN ({placeholders})", selected_ids)
    records = c.fetchall()

    if action == 'delete':
        for rec in records:
            r_id = rec[0]
            pdf_name = rec[1]
            signed_file = rec[2]
            
            if pdf_name:
                docx_name = pdf_name.replace('.pdf', '.docx')
                pdf_path = os.path.join(PDF_FOLDER, pdf_name)
                docx_path = os.path.join(DOCX_FOLDER, docx_name)
                if os.path.exists(pdf_path): os.remove(pdf_path)
                if os.path.exists(docx_path): os.remove(docx_path)
                
            if signed_file:
                signed_path = os.path.join(PDF_FOLDER, signed_file)
                if os.path.exists(signed_path): os.remove(signed_path)
                
            c.execute("DELETE FROM history WHERE id=?", (r_id,))
            
        conn.commit()
        conn.close()
        return redirect(url_for('history'))
        
    elif action == 'zip':
        memory_file = BytesIO()
        with zipfile.ZipFile(memory_file, 'w') as zf:
            for rec in records:
                pdf_name = rec[1]
                if pdf_name:
                    pdf_path = os.path.join(PDF_FOLDER, pdf_name)
                    if os.path.exists(pdf_path): zf.write(pdf_path, pdf_name)
        memory_file.seek(0)
        conn.close()
        return send_file(memory_file, download_name='documents.zip', as_attachment=True)
        
    elif action == 'merge':
        merger = PdfMerger()
        for rec in records:
            pdf_name = rec[1]
            if pdf_name:
                pdf_path = os.path.join(PDF_FOLDER, pdf_name)
                if os.path.exists(pdf_path): merger.append(pdf_path)
        merged_path = os.path.join(PDF_FOLDER, 'merged_documents.pdf')
        merger.write(merged_path)
        merger.close()
        conn.close()
        return send_file(merged_path, as_attachment=True)
        
    # 🌟 ย้าย elif ของ post_excel ขึ้นมาต่อตรงนี้ให้อยู่ในกลุ่มเดียวกัน
    elif action == 'post_excel':
        import openpyxl
        import re
        from datetime import datetime
        
        # 1. โหลดไฟล์ Template Excel
        template_path = os.path.join('excel_templates', 'post_template.xlsx')
        if not os.path.exists(template_path):
            conn.close()
            return "ไม่พบไฟล์ Template: excel_templates/post_template.xlsx", 404
            
        wb = openpyxl.load_workbook(template_path)
        template_ws = wb.active
        template_ws.title = "หน้าที่ 1"
        
        # ฟังก์ชันสกัดจังหวัดออกจากที่อยู่
        def extract_province(address_text):
            if not address_text: return ""
            address_text = " ".join(address_text.split()) 
            if 'กรุงเทพ' in address_text or 'กทม' in address_text: return 'กรุงเทพมหานคร'
            match = re.search(r'(?:จ\.|จังหวัด)\s*([ก-๙]+)', address_text)
            if match: return match.group(1)
            return address_text[-15:].strip()

        # 🌟 สร้างวันที่ปัจจุบันในรูปแบบภาษาไทย
        thai_months = ["", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"]
        now = datetime.now()
        today_thai = f"{now.day} {thai_months[now.month]} {now.year + 543}"

        # กำหนดจำนวนคนต่อ 1 หน้า เป็น 16 คน
        ITEMS_PER_PAGE = 16 
        
        # 2. แบ่งข้อมูลรายชื่อทั้งหมดออกเป็นกลุ่มๆ ตามจำนวนหน้า
        chunks = [records[i:i + ITEMS_PER_PAGE] for i in range(0, len(records), ITEMS_PER_PAGE)]
        
        for page_idx, chunk in enumerate(chunks):
            if page_idx == 0:
                ws = template_ws
            else:
                ws = wb.copy_worksheet(template_ws)
                ws.title = f"หน้าที่ {page_idx + 1}"
                
            # 🌟 สั่งเขียนวันที่ปัจจุบันทับลงไปที่มุมขวาบน (คอลัมน์ 15 / แถว 1)
            ws.cell(row=1, column=15, value=f"วันที่ {today_thai}")
                
            start_row = 9 # แถวเริ่มต้นที่จะพิมพ์ชื่อ
            
            # ลบคำว่า {{name}} กับ {{province}} ออกจากหน้า Template ก่อนเขียนทับ
            ws.cell(row=9, column=4, value="") 
            ws.cell(row=9, column=9, value="")
            
            for i, rec in enumerate(chunk):
                global_idx = (page_idx * ITEMS_PER_PAGE) + i + 1 
                r_id = rec[0]
                
                c.execute("SELECT name, address FROM history WHERE id=?", (r_id,))
                user_data = c.fetchone()
                
                if user_data:
                    name = user_data[0]
                    address = user_data[1]
                    province = extract_province(address) 
                    
                    current_row = start_row + i
                    # ยิงเป้าให้ตรงกับคอลัมน์หลัก
                    ws.cell(row=current_row, column=1, value=global_idx) # ลำดับ (Col A)
                    ws.cell(row=current_row, column=4, value=name)       # ชื่อผู้รับ (Col D)
                    ws.cell(row=current_row, column=9, value=province)   # ปลายทาง (Col I)
            
            # 3. แก้ไขข้อความสรุปยอด (ใส่ตรงพิกัดแถว 25 และ 26 เป๊ะๆ)
            items_in_sheet = len(chunk)
            ws.cell(row=25, column=10, value=f"     ไปรษณีย์ภัณฑ์ธรรมดา   รวม   จำนวน ...{items_in_sheet}... ชิ้น")
            ws.cell(row=26, column=14, value=f"รวมทั้งสิ้น {items_in_sheet} ชิ้น")

        # 4. บันทึกและส่งไฟล์ให้ดาวน์โหลด
        memory_file = BytesIO()
        wb.save(memory_file)
        memory_file.seek(0)
        conn.close()
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"Post_Delivery_{timestamp}.xlsx"
        return send_file(memory_file, download_name=filename, as_attachment=True)
    elif action == 'envelope':
        from docxtpl import DocxTemplate
        from docx import Document
        from docxcompose.composer import Composer
        from datetime import datetime
        
        master_doc = None
        composer = None
        
        # สร้างโฟลเดอร์ชั่วคราว (Temp) เพื่อเก็บไฟล์ซองจดหมายก่อนรวม
        temp_dir = tempfile.mkdtemp()
        
        # 🌟 1. สร้างดิกชันนารี (Dictionary) แมปชื่อสาขาให้ตรงกับชื่อไฟล์ Template ของคุณ
        # (คุณสามารถเพิ่มหรือแก้ไขชื่อไฟล์ด้านขวาให้ตรงกับไฟล์ที่คุณมีในโฟลเดอร์ได้เลย)
        #ต้องเพิ่มสาขา 
        branch_template_map = {
            'Pri': 'envelope_Pridi.docx',
            'Puey': 'envelope_Puey.docx',
            'Nong': 'envelope_Nong.docx'
            # ถ้ามีสาขาอื่นอีก ให้ใส่ลูกน้ำแล้วเพิ่มบรรทัดเข้าไปครับ เช่น 'TU': 'envelope_TU.docx'
        }
        
        for idx, rec in enumerate(records):
            r_id = rec[0]
            
            # 🌟 2. ดึงข้อมูล branch (สาขา) เพิ่มเข้ามาจากฐานข้อมูล
            c.execute("SELECT doc_no, name, address, branch FROM history WHERE id=?", (r_id,))
            user_data = c.fetchone()
            
            if user_data:
                doc_no = user_data[0] if user_data[0] else "" 
                name = user_data[1]
                address = user_data[2] if user_data[2] else ""
                branch = user_data[3] # รหัสสาขา เช่น 'Pri'
                
                # 🌟 3. หาชื่อไฟล์ Template จากสาขา
                # ถ้าหาใน map ไม่เจอ จะใช้ชื่อ default เป็น envelope_ตามด้วยชื่อสาขา.docx
                template_filename = branch_template_map.get(branch, f"envelope_{branch}.docx")
                template_path = os.path.join('docx_templates', template_filename)
                
                # ดักจับ Error ถ้าลืมเอาไฟล์ Template ไปใส่
                if not os.path.exists(template_path):
                    conn.close()
                    shutil.rmtree(temp_dir, ignore_errors=True)
                    return f"ไม่พบไฟล์ Template ของสาขานี้: {template_path}", 404
                
                # เตรียมข้อมูลสำหรับหยอดลง Template
                context = {
                    'doc_no': doc_no,
                    'name': name,
                    'address': address
                }
                
                # 4. สร้างหน้าซองจดหมายตาม Template ที่เลือก
                doc = DocxTemplate(template_path)
                doc.render(context)
                
                temp_filename = os.path.join(temp_dir, f"temp_env_{idx}.docx")
                doc.save(temp_filename)
                
                # 5. นำมาเย็บรวมกัน
                if master_doc is None:
                    master_doc = Document(temp_filename)
                    composer = Composer(master_doc)
                    
                    # 🌟 จำค่าขนาดหน้ากระดาษของ Template ซองแรกเอาไว้
                    master_section = master_doc.sections[0]
                    page_width = master_section.page_width
                    page_height = master_section.page_height
                    margin_top = master_section.top_margin
                    margin_bottom = master_section.bottom_margin
                    margin_left = master_section.left_margin
                    margin_right = master_section.right_margin
                    orient = master_section.orientation
                else:
                    doc_to_append = Document(temp_filename)
                    
                    # 🌟 บังคับตั้งค่าหน้ากระดาษของซองคนถัดไป ให้ "เท่ากับ" ซองแรกเป๊ะๆ
                    for section in doc_to_append.sections:
                        section.page_width = page_width
                        section.page_height = page_height
                        section.top_margin = margin_top
                        section.bottom_margin = margin_bottom
                        section.left_margin = margin_left
                        section.right_margin = margin_right
                        section.orientation = orient

                    # บังคับตัดขึ้นหน้าใหม่ก่อนนำซองคนถัดไปมาต่อ
                    master_doc.add_page_break()
                    
                    composer.append(doc_to_append)
                    
        conn.close()
        
        # 6. บันทึกและส่งไฟล์ให้ดาวน์โหลด
        if master_doc:
            memory_file = BytesIO()
            master_doc.save(memory_file)
            memory_file.seek(0)
            
            shutil.rmtree(temp_dir, ignore_errors=True)
            
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"Envelopes_Merged_{timestamp}.docx"
            
            return send_file(memory_file, download_name=filename, as_attachment=True)
        else:
            shutil.rmtree(temp_dir, ignore_errors=True)
            return "ไม่สามารถสร้างซองจดหมายได้ อาจไม่มีข้อมูลผู้รับ", 400
        
        
@app.route('/api/sign_document', methods=['POST'])
def sign_document():
    if session.get('role') != 'signer': 
        return jsonify({"status": "error", "message": "ไม่มีสิทธิ์ใช้งานส่วนนี้"}), 403
        
    username = session.get('username')
    doc_id = request.form.get('document_id')
    use_saved = request.form.get('use_saved') == 'true' # 🌟 ตรวจสอบว่าหัวหน้าขอใช้ลายเซ็นเดิมไหม
    save_signature = request.form.get('save_signature') == 'true' # 🌟 ตรวจสอบว่าหัวหน้าต้องการเซฟลายเซ็นไหม
    signature_file = request.files.get('signature')
    
    p_x = float(request.form.get('x', 0))
    p_y = float(request.form.get('y', 0))
    p_w = float(request.form.get('w', 0.2))
    p_h = float(request.form.get('h', 0.1))
    
    if not doc_id:
        return jsonify({"status": "error", "message": "ไม่พบ ID เอกสาร"}), 400
        
    img_path = None
    is_temp_file = False
    
    # 🌟 ตรรกะใหม่สำหรับการดึงหรือเซฟลายเซ็น
    if use_saved:
        img_path = os.path.join(SIGNATURE_FOLDER, f"{username}.png")
        if not os.path.exists(img_path):
            return jsonify({"status": "error", "message": "ไม่พบไฟล์ลายเซ็นที่เคยบันทึกไว้"}), 400
    else:
        if not signature_file or signature_file.filename == '':
            return jsonify({"status": "error", "message": "กรุณาอัปโหลดหรือวาดลายเซ็น"}), 400
            
        img_path = f"temp_sig_{doc_id}.png"
        signature_file.save(img_path)
        is_temp_file = True
        
        # 🌟 หากติ๊กให้เซฟลายเซ็น ให้คัดลอกไฟล์ไปที่ SIGNATURE_FOLDER
        if save_signature:
            perm_path = os.path.join(SIGNATURE_FOLDER, f"{username}.png")
            shutil.copy(img_path, perm_path)

    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    c.execute("SELECT file_name FROM history WHERE id=?", (doc_id,))
    record = c.fetchone()
    
    if not record:
        conn.close()
        if is_temp_file and os.path.exists(img_path): os.remove(img_path)
        return jsonify({"status": "error", "message": "ไม่พบเอกสารในระบบ"}), 404
        
    pdf_name = record[0]
    original_pdf_path = os.path.join(PDF_FOLDER, pdf_name)
    
    try:
        doc = fitz.open(original_pdf_path)
        page = doc[0] 
        page_width = page.rect.width
        page_height = page.rect.height
        
        x0 = page_width * p_x
        y0 = page_height * p_y
        x1 = x0 + (page_width * p_w)
        y1 = y0 + (page_height * p_h)
        
        rect = fitz.Rect(x0, y0, x1, y1) 
        page.insert_image(rect, filename=img_path)
        
        signed_pdf_name = f"signed_{pdf_name}"
        signed_pdf_path = os.path.join(PDF_FOLDER, signed_pdf_name)
        
        doc.save(signed_pdf_path)
        doc.close()
        
        c.execute("UPDATE history SET status='Signed', signed_file=? WHERE id=?", (signed_pdf_name, doc_id))
        conn.commit()
        
        # 🌟 ถ้าไฟล์เป็นไฟล์ temp ให้ลบทิ้ง แต่ถ้าใช้ไฟล์เดิมไม่ต้องลบ
        if is_temp_file and os.path.exists(img_path): 
            os.remove(img_path)
            
        return jsonify({"status": "success", "message": "ลงลายเซ็นสำเร็จเรียบร้อย!"})
    except Exception as e:
        if is_temp_file and os.path.exists(img_path): os.remove(img_path)
        return jsonify({"status": "error", "message": str(e)})
    finally:
        conn.close()

@app.route('/view_pdf/<int:record_id>')
def view_pdf(record_id):
    if session.get('role') != 'admin': 
        return redirect(url_for('login'))
    
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    c.execute("SELECT file_name, signed_file FROM history WHERE id=?", (record_id,))
    record = c.fetchone()
    conn.close()

    if record:
        pdf_name = record[1] if record[1] else record[0]
        
        if pdf_name:
            pdf_path = os.path.join(PDF_FOLDER, pdf_name)
            
            max_retries = 10
            while not os.path.exists(pdf_path) and max_retries > 0:
                time.sleep(1)
                max_retries -= 1
                
            if os.path.exists(pdf_path):
                return send_file(pdf_path, as_attachment=False)
            else:
                return "ระบบกำลังสร้างไฟล์ PDF กรุณารอสักครู่แล้วลองรีเฟรชหน้าใหม่อีกครั้ง", 404
                
    return "ไม่พบไฟล์ PDF ในระบบ", 404

@app.route('/upload_custom', methods=['GET', 'POST'])
def upload_custom():
    if session.get('role') != 'admin': 
        return redirect(url_for('login'))
    if request.method == 'POST':
        doc_no = request.form.get('doc_no')
        date = request.form.get('date')
        name = request.form.get('name')
        branch = request.form.get('branch')
        
        uploaded_file = request.files.get('custom_word')
        
        if uploaded_file and uploaded_file.filename.endswith('.docx'):
            timestamp = int(time.time())
            safe_doc_no = doc_no.replace('/', '_').replace('\\', '_')
            filename_base = f"Custom_{safe_doc_no}_{timestamp}"
            
            docx_filename = f"{filename_base}.docx"
            pdf_filename = f"{filename_base}.pdf"
            
            docx_path = os.path.join(DOCX_FOLDER, docx_filename)
            pdf_path = os.path.join(PDF_FOLDER, pdf_filename)
            
            uploaded_file.save(docx_path)
            
            convert_to_pdf_background(docx_path, pdf_path)
            
            conn = sqlite3.connect('database.db')
            c = conn.cursor()
            
            c.execute("""
                INSERT INTO history (
                    doc_no, date, name, pronoun,
                    title, qt, nc, file_name, branch, status, address, phone, email
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (doc_no, date, name, 'ท่าน (อัปโหลดเอง)', 'ดูในไฟล์แนบ (อัปโหลดเอง)', 1, 'รายการ', pdf_filename, branch, 'Unsigned', '', '', ''))
            
            conn.commit()
            conn.close()
            
            return redirect(url_for('history'))

    return render_template('upload_custom.html')

@app.route('/replace_word/<int:record_id>', methods=['POST'])
def replace_word(record_id):
    if session.get('role') != 'admin': 
        return redirect(url_for('login'))
        
    uploaded_file = request.files.get('replacement_word')
    if not uploaded_file or not uploaded_file.filename.endswith('.docx'):
        return "กรุณาอัปโหลดไฟล์ .docx เท่านั้น", 400
        
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    c.execute("SELECT file_name, signed_file, doc_no FROM history WHERE id=?", (record_id,))
    record = c.fetchone()
    
    if record:
        pdf_name = record[0]
        signed_file = record[1]
        doc_no = record[2]
        
        if pdf_name:
            docx_name = pdf_name.replace('.pdf', '.docx')
            pdf_path = os.path.join(PDF_FOLDER, pdf_name)
            docx_path = os.path.join(DOCX_FOLDER, docx_name)
            
            # 1. บันทึกไฟล์ Word ใหม่ ทับไฟล์เดิม
            uploaded_file.save(docx_path)
            
            # 2. สั่งแปลงเป็น PDF ใหม่เบื้องหลัง
            pdf_thread = threading.Thread(target=convert_to_pdf_background, args=(docx_path, pdf_path))
            pdf_thread.start()
            
            # 3. เคลียร์ไฟล์ลายเซ็นเก่าทิ้ง (ถ้ามี) แล้วรีเซ็ตสถานะ เพื่อป้องกันไฟล์ไม่ตรงกัน
            new_status = 'Draft' if (not doc_no or doc_no == 'Draft' or doc_no == '') else 'Unsigned'
            c.execute("UPDATE history SET status=?, signed_file='' WHERE id=?", (new_status, record_id))
            
            if signed_file:
                signed_path = os.path.join(PDF_FOLDER, signed_file)
                if os.path.exists(signed_path):
                    os.remove(signed_path)
                    
    conn.commit()
    conn.close()
    return redirect(url_for('history'))

@app.route('/send_to_google', methods=['POST'])
def send_to_google():
    if session.get('role') != 'admin': 
        return redirect(url_for('login'))

    selected_ids = request.form.getlist('selected_ids')
    
    if not selected_ids:
        return "กรุณาเลือกอย่างน้อย 1 รายการก่อนกดส่ง", 400

    conn = sqlite3.connect('database.db')
    c = conn.cursor()

    for record_id in selected_ids:
        c.execute("SELECT date, doc_no, pronoun, name, file_name, branch, address, phone, email FROM history WHERE id = ?", (record_id,))
        row = c.fetchone()
        
        if row:
            db_date, d_no, pronoun, name, pdf_filename, branch, address, phone, email = row
            pdf_path = os.path.join(PDF_FOLDER, pdf_filename)
            
            address = address if address else ""
            phone = phone if phone else ""
            email = email if email else ""
            
            # 1. โยนไฟล์ PDF ขึ้น Google Drive
            try:
                file_metadata = {'name': pdf_filename, 'parents': [DRIVE_FOLDER_ID]}
                media = MediaFileUpload(pdf_path, mimetype='application/pdf')
                
                drive_file = drive_service.files().create(
                    body=file_metadata, 
                    media_body=media, 
                    fields='id, webViewLink'
                ).execute()
                pdf_drive_link = drive_file.get('webViewLink')
            except Exception as e:
                print(f"Drive Error สำหรับเอกสาร {d_no}: {e}")
                pdf_drive_link = "Upload Failed"

            # 2. เอาข้อมูลลง Google Sheet (เลือกชีตล่าสุดอัตโนมัติ)
            try:
                spreadsheet_metadata = sheets_service.spreadsheets().get(spreadsheetId=SHEETS_ID).execute()
                sheets = spreadsheet_metadata.get('sheets', '')
                
                latest_sheet_name = sheets[-1]['properties']['title']
                latest_sheet_id = sheets[-1]['properties']['sheetId']
                
                y, m, d = db_date.split('-')
                thai_months = ["", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"]
                word_date = f"{int(d)} {thai_months[int(m)]} {int(y)+543}"
                
                branch_map = {
                    'Pridi': 'หอสมุดปรีดี', 'Puay': 'หอสมุดป๋วย', 'Law': 'ห้องสมุดสัญญา',
                    'Business': 'ห้องสมุดสังเวียน', 'Political': 'ห้องสมุดดิเรก', 'JC': 'ห้องสมุดวารสาร',
                    'Economic': 'ห้องสมุดป๋วยฯ (Econ)', 'Medicine': 'ห้องสมุดนงเยาว์', 'Lampang': 'ห้องสมุดบุญชู',
                    'Pattaya': 'ห้องสมุดพัทยา', 'Public': 'ห้องสมุดประชาชน'
                }
                thai_branch = branch_map.get(branch, branch)

                c.execute("SELECT title FROM history WHERE id = ?", (record_id,))
                title_row = c.fetchone()
                raw_titles = title_row[0] if title_row and title_row[0] else ""
                
                book_lines = [line.strip() for line in raw_titles.split(',') if line.strip()]
                formatted_books = ""
                if len(book_lines) > 1:
                    formatted_books = "\n".join([f"{i+1}. {b}" for i, b in enumerate(book_lines)])
                elif len(book_lines) == 1:
                    formatted_books = book_lines[0]
                else:
                    formatted_books = "ดูรายละเอียดใน PDF"

                row_data = [
                    word_date,              # A: วันที่ (Date)
                    name,                   # B: ชื่อ-นามสกุลผู้บริจาค (Name)
                    address,                # C: หน่วยงานที่บริจาค (Address) 
                    formatted_books,        # D: รายการหนังสือ
                    thai_branch,            # E: ห้องสมุดที่รับบริจาค
                    "",                     # F: ประเภท
                    "",                     # G: จำนวนทั้งหมด
                    "", "", "", "", "",     # H - L: ช่องว่าง
                    d_no,                   # M: เลขหนังสือ (doc_no)
                    email,                  # N: อีเมล 
                    phone,                  # O: เบอร์โทร 
                    pdf_drive_link          # P: ลิงก์ PDF Drive
                ]
                
                result = sheets_service.spreadsheets().values().get(spreadsheetId=SHEETS_ID, range=f"{latest_sheet_name}!A:A").execute()
                values = result.get('values', [])
                
                insert_row_index = len(values) + 1 
                month_str_to_num = {name: i for i, name in enumerate(thai_months) if i > 0}
                
                for i, row_val in enumerate(values):
                    if i < 2: continue 
                    
                    if row_val and len(row_val) > 0:
                        sheet_date_str = row_val[0].strip()
                        try:
                            parts = sheet_date_str.split()
                            if len(parts) >= 3:
                                s_d = int(parts[0])
                                s_m = month_str_to_num.get(parts[1], 0)
                                s_y = int(parts[2])
                                if s_y > 2500: s_y -= 543
                                sheet_db_date = f"{s_y:04d}-{s_m:02d}-{s_d:02d}"
                                
                                if db_date < sheet_db_date:
                                    insert_row_index = i + 1
                                    break
                        except Exception:
                            continue
                
                batch_update_request = {
                    "requests": [{
                        "insertDimension": {
                            "range": {
                                "sheetId": latest_sheet_id, 
                                "dimension": "ROWS",
                                "startIndex": insert_row_index - 1,
                                "endIndex": insert_row_index
                            },
                            "inheritFromBefore": True 
                        }
                    }]
                }
                sheets_service.spreadsheets().batchUpdate(spreadsheetId=SHEETS_ID, body=batch_update_request).execute()
                
                range_to_update = f"{latest_sheet_name}!A{insert_row_index}:P{insert_row_index}"
                sheets_service.spreadsheets().values().update(
                    spreadsheetId=SHEETS_ID, range=range_to_update,
                    valueInputOption='USER_ENTERED', body={'values': [row_data]}
                ).execute()

                c.execute("UPDATE history SET status='Completed' WHERE id=?", (record_id,))

            except Exception as e:
                print(f"Sheet Error สำหรับเอกสาร {d_no}: {e}")
                
    conn.commit()
    conn.close()
    
    return redirect(url_for('history', success='sheet'))

@app.route('/send_email', methods=['POST'])
def send_email():
    if session.get('role') != 'admin': 
        return redirect(url_for('login'))
        
    record_id = request.form.get('record_id')
    sender_email = request.form.get('sender_email')
    sender_password = request.form.get('sender_password')
    provider = request.form.get('provider')
    
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    c.execute("SELECT name, email, doc_no, branch, file_name, signed_file FROM history WHERE id=?", (record_id,))
    record = c.fetchone()
    conn.close()
    
    if not record:
        return "ไม่พบข้อมูล", 404
        
    name, recipient_email, doc_no, branch, file_name, signed_file = record
    
    pdf_to_send = signed_file if signed_file else file_name
    pdf_path = os.path.join(PDF_FOLDER, pdf_to_send)
    
    if not os.path.exists(pdf_path):
        return "ไม่พบไฟล์ PDF", 404

    if provider == 'gmail':
        smtp_server = "smtp.gmail.com"
        smtp_port = 587
    else: 
        smtp_server = "smtp.office365.com"
        smtp_port = 587
        
    msg = MIMEMultipart()
    msg['From'] = sender_email
    msg['To'] = recipient_email
    msg['Subject'] = f"จัดส่งเอกสารหนังสือขอบคุณ (เลขที่ {doc_no})"
    
    branch_map = {
        'Pridi': 'หอสมุดปรีดี พนมยงค์', 'Puay': 'หอสมุดป๋วย อึ๊งภากรณ์', 'Law': 'ห้องสมุดสัญญา ธรรมศักดิ์',
        'Business': 'ห้องสมุดสังเวียน อินทรวิชัย', 'Political': 'ห้องสมุดดิเรก ชัยนาม', 'JC': 'ห้องสมุดวารสารศาสตร์',
        'Economic': 'ห้องสมุดป๋วยฯ (เศรษฐศาสตร์)', 'Medicine': 'ห้องสมุดนงเยาว์ ชัยเสรี', 'Lampang': 'ห้องสมุดบุญชู ตรีทอง',
        'Pattaya': 'ห้องสมุดพัทยา', 'Public': 'ห้องสมุดประชาชน'
    }
    thai_branch = branch_map.get(branch, branch)
    
    body = f"""
    <div style="font-family: Arial, sans-serif; color: #333; line-height: 1.6;">
        <p>เรียน <strong>{name}</strong>,</p>
        <p>ทาง <strong>{thai_branch}</strong> มหาวิทยาลัยธรรมศาสตร์ ขอขอบพระคุณท่านเป็นอย่างยิ่งที่ได้ให้ความอนุเคราะห์บริจาคทรัพยากรสารสนเทศให้แก่ห้องสมุด</p>
        <p>ทั้งนี้ ทางเราได้แนบ <strong>"หนังสือขอบคุณ"</strong> (เอกสารเลขที่ {doc_no}) มาพร้อมกับอีเมลฉบับนี้เรียบร้อยแล้ว</p>
        <br>
        <p>ขอแสดงความนับถือ,</p>
        <p><i>{thai_branch}</i></p>
    </div>
    """
    msg.attach(MIMEText(body, 'html'))
    
    with open(pdf_path, "rb") as f:
        attach = MIMEApplication(f.read(), _subtype="pdf")
        attach.add_header('Content-Disposition', 'attachment', filename=pdf_to_send)
        msg.attach(attach)
        
    try:
        server = smtplib.SMTP(smtp_server, smtp_port)
        server.starttls() 
        server.login(sender_email, sender_password)
        server.send_message(msg)
        server.quit()
        
        return redirect(url_for('history', success='email'))
    except Exception as e:
        print("Email Error:", e)
        return f"เกิดข้อผิดพลาดในการส่งอีเมล: {str(e)}", 500

@app.route('/api/summary_text', methods=['POST'])
def summary_text():
    if session.get('role') != 'admin':
        return jsonify({'error': 'Unauthorized'}), 403

    selected_ids = request.json.get('selected_ids', [])
    if not selected_ids:
        return jsonify({'text': 'กรุณาเลือกรายการ'})

    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    placeholders = ','.join('?' * len(selected_ids))
    
    c.execute(f"SELECT name, address FROM history WHERE id IN ({placeholders}) ORDER BY id ASC", selected_ids)
    records = c.fetchall()
    conn.close()

    lines = []
    for i, rec in enumerate(records, 1):
        name = rec[0] if rec[0] else "ไม่ระบุ"
        address = rec[1] if rec[1] else "-"
        
        lines.append(f"{i}. ชื่อ: {name}\n   ที่อยู่: {address}\n   " + "-"*20)

    return jsonify({'text': '\n'.join(lines)})

@app.route('/api/delete_signature', methods=['POST'])
def delete_signature():
    if session.get('role') != 'signer': 
        return jsonify({"status": "error", "message": "ไม่มีสิทธิ์ใช้งานส่วนนี้"}), 403
        
    username = session.get('username')
    sig_path = os.path.join(SIGNATURE_FOLDER, f"{username}.png")
    
    try:
        # เช็กว่ามีไฟล์ลายเซ็นอยู่ไหม ถ้ามีให้ลบทิ้ง
        if os.path.exists(sig_path):
            os.remove(sig_path)
            return jsonify({"status": "success", "message": "ลบลายเซ็นเดิมเรียบร้อยแล้ว"})
        else:
            return jsonify({"status": "error", "message": "ไม่พบไฟล์ลายเซ็นในระบบ"})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)})

if __name__ == '__main__':
    app.run(debug=True)