import os
import re
import sqlite3
import sys
from datetime import datetime
from flask import Flask, render_template, request, send_file
from docx import Document
from docx.shared import Pt
from werkzeug.utils import secure_filename

# ---------- ПУТИ (работают локально, в exe и в Docker) ----------
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# На хостинге (Render) /app — read-only, пишем в /tmp
IS_CLOUD = os.environ.get('RENDER') == 'true' or os.path.exists('/.dockerenv')
DATA_DIR = '/tmp/service_cards_data' if IS_CLOUD else BASE_DIR

UPLOAD_FOLDER = os.path.join(DATA_DIR, 'uploads')
DB_PATH = os.path.join(DATA_DIR, 'service_cards.db')

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', 'change-me-in-prod')

ENCOURAGEMENT_WEIGHTS = {
    'благодарность': 1,
    'снятие ранее примененного взыскания': 1,
    'ценный подарок': 3,
    'награждение грамотой': 2,
    'награждение государственной наградой': 10,
    'досрочное присвоение очередного воинского звания': 5,
    'присвоение очередного воинского звания на одну ступень выше': 4,
    'награждение именным холодным или огнестрельным оружием': 8,
    'занесение на Доску почета': 4,
    'награждение нагрудным знаком отличника': 3,
    'занесение в Книгу почета': 3,
}

PENALTY_WEIGHTS = {
    'выговор': -2,
    'строгий выговор': -3,
    'лишение очередного увольнения': -3,
    'назначение вне очереди в наряд': -1,
    'дисциплинарный арест': -5,
    'лишение нагрудного знака отличника': -3,
    'предупреждение о неполном служебном соответствии': -4,
    'снижение в должности': -5,
    'снижение в воинском звании': -6,
    'досрочное увольнение': -10,
}

BASE_SCORE = 100


# ---------- БАЗА ДАННЫХ ----------

def init_db():
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute('''
        CREATE TABLE IF NOT EXISTS records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            upload_id INTEGER,
            filename TEXT,
            record_type TEXT,
            full_name TEXT,
            rank TEXT,
            position TEXT,
            description TEXT,
            weight INTEGER,
            event_date TEXT,
            order_info TEXT,
            created_at TEXT
        )
    ''')
    cur.execute('''
        CREATE TABLE IF NOT EXISTS uploads (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            filename TEXT,
            uploaded_at TEXT
        )
    ''')
    conn.commit()
    conn.close()


init_db()


def save_upload(filename):
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute('INSERT INTO uploads (filename, uploaded_at) VALUES (?, ?)',
                (filename, datetime.now().isoformat()))
    upload_id = cur.lastrowid
    conn.commit()
    conn.close()
    return upload_id


def save_record(upload_id, filename, record_type, row_cells, description, weight, event_date):
    full_name = ''
    rank = ''
    position = ''
    order_info = ''
    rank_markers = ('ряд', 'серж', 'ефрейтор', 'прапор', 'лейтен', 'капитан', 'майор', 'старш')
    pos_markers = ('стрел', 'водител', 'командир', 'зам', 'наводчик', 'механ', 'связист', 'сапер', 'сапёр')

    for cell in row_cells:
        c = (cell or '').strip()
        low = c.lower()
        if any(m in low for m in rank_markers):
            rank = c
        if any(m in low for m in pos_markers):
            if not position:
                position = c
        if 'приказ' in low or re.search(r'\d{2}\.\d{2}\.\d{4}', c):
            if not order_info:
                order_info = c
        if not full_name and re.fullmatch(r'[А-ЯЁ][а-яё\-]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.', c):
            full_name = c

    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute('''
        INSERT INTO records
        (upload_id, filename, record_type, full_name, rank, position,
         description, weight, event_date, order_info, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (upload_id, filename, record_type, full_name, rank, position,
          description, weight, event_date, order_info, datetime.now().isoformat()))
    conn.commit()
    conn.close()


# ---------- ПАРСИНГ DOCX ----------

def normalize(text):
    return re.sub(r'\s+', ' ', (text or '').strip().lower())


def find_key_weight(text, weights):
    t = normalize(text)
    for key, w in weights.items():
        if key in t:
            return w
    return 0


def extract_date(text):
    m = re.search(r'(\d{2})\.(\d{2})\.(\d{4})', text or '')
    if m:
        return f'{m.group(3)}-{m.group(2)}-{m.group(1)}'
    return ''


def extract_from_docx(path):
    doc = Document(path)
    result = {
        'full_text': [],
        'encouragements': [],
        'penalties': [],
        'tables_found': 0,
    }

    for p in doc.paragraphs:
        if p.text.strip():
            result['full_text'].append(p.text.strip())

    for table in doc.tables:
        rows = table.rows
        if not rows:
            continue

        header_text = ' '.join(cell.text for cell in rows[0].cells).lower()
        table_type = None
        if 'поощр' in header_text:
            table_type = 'encouragement'
        elif 'взыск' in header_text or 'основание' in header_text:
            table_type = 'penalty'

        if table_type:
            result['tables_found'] += 1
            for row in rows[1:]:
                cells = [c.text.strip() for c in row.cells]
                if not any(cells):
                    continue

                weights = ENCOURAGEMENT_WEIGHTS if table_type == 'encouragement' else PENALTY_WEIGHTS
                weight = 0
                matched_text = ''
                for cell in cells:
                    w = find_key_weight(cell, weights)
                    if w != 0:
                        weight = w
                        matched_text = cell
                        break

                entry = {
                    'cells': cells,
                    'text': matched_text or ' | '.join(cells),
                    'weight': weight,
                }
                if table_type == 'encouragement':
                    result['encouragements'].append(entry)
                else:
                    result['penalties'].append(entry)

    if not result['encouragements'] and not result['penalties']:
        for line in result['full_text']:
            w = find_key_weight(line, ENCOURAGEMENT_WEIGHTS)
            if w:
                result['encouragements'].append({'text': line, 'weight': w, 'cells': [line]})
                continue
            w = find_key_weight(line, PENALTY_WEIGHTS)
            if w:
                result['penalties'].append({'text': line, 'weight': w, 'cells': [line]})

    return result


def compute_rating(data):
    enc_score = sum(e['weight'] for e in data['encouragements'])
    pen_score = sum(p['weight'] for p in data['penalties'])
    total = BASE_SCORE + enc_score + pen_score
    normalized = max(0, min(100, total))

    if normalized >= 85:
        grade = 'Отлично'
    elif normalized >= 70:
        grade = 'Хорошо'
    elif normalized >= 50:
        grade = 'Удовлетворительно'
    else:
        grade = 'Неудовлетворительно'

    return {
        'base': BASE_SCORE,
        'encouragement_score': enc_score,
        'penalty_score': pen_score,
        'total': total,
        'normalized': normalized,
        'grade': grade,
        'encouragements_count': len(data['encouragements']),
        'penalties_count': len(data['penalties']),
    }


# ---------- МАРШРУТЫ ----------

@app.route('/', methods=['GET'])
def index():
    return render_template('index.html', error=None, records=[],
                           date_from='', date_to='', enc_count=0, pen_count=0)


@app.route('/upload', methods=['POST'])
def upload():
    file = request.files.get('file')
    if not file or not file.filename:
        return render_template('index.html', error='Файл не выбран.')

    if not file.filename.lower().endswith('.docx'):
        return render_template('index.html', error='Поддерживаются только файлы .docx')

    filename = secure_filename(file.filename) or 'card.docx'
    path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(path)

    try:
        data = extract_from_docx(path)
    except Exception as e:
        return render_template('index.html', error=f'Ошибка чтения файла: {e}')

    rating = compute_rating(data)

    upload_id = save_upload(filename)
    for e in data['encouragements']:
        save_record(upload_id, filename, 'encouragement',
                    e['cells'], e['text'], e['weight'],
                    extract_date(' '.join(e['cells'])))
    for p in data['penalties']:
        save_record(upload_id, filename, 'penalty',
                    p['cells'], p['text'], p['weight'],
                    extract_date(' '.join(p['cells'])))

    return render_template('index.html',
                           filename=filename,
                           data=data,
                           rating=rating,
                           error=None,
                           records=[],
                           date_from='', date_to='',
                           enc_count=0, pen_count=0)


@app.route('/report', methods=['GET', 'POST'])
def report():
    records = []
    date_from = request.form.get('date_from', '')
    date_to = request.form.get('date_to', '')

    if request.method == 'POST' and (date_from or date_to):
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        query = 'SELECT * FROM records WHERE 1=1'
        params = []
        if date_from:
            query += ' AND event_date >= ?'
            params.append(date_from)
        if date_to:
            query += ' AND event_date <= ?'
            params.append(date_to)
        query += ' ORDER BY event_date, id'
        cur.execute(query, params)
        records = cur.fetchall()
        conn.close()

    enc_count = sum(1 for r in records if r['record_type'] == 'encouragement')
    pen_count = sum(1 for r in records if r['record_type'] == 'penalty')

    return render_template('index.html',
                           error=None,
                           records=records,
                           date_from=date_from,
                           date_to=date_to,
                           enc_count=enc_count,
                           pen_count=pen_count)


@app.route('/report/download', methods=['POST'])
def report_download():
    date_from = request.form.get('date_from', '')
    date_to = request.form.get('date_to', '')

    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    query = 'SELECT * FROM records WHERE 1=1'
    params = []
    if date_from:
        query += ' AND event_date >= ?'
        params.append(date_from)
    if date_to:
        query += ' AND event_date <= ?'
        params.append(date_to)
    query += ' ORDER BY event_date, id'
    cur.execute(query, params)
    records = cur.fetchall()
    conn.close()

    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)

    doc.add_heading('Выписка по дисциплинарной практике', 0)
    if date_from or date_to:
        doc.add_paragraph(f'Период: с {date_from or "..."} по {date_to or "..."}')

    table = doc.add_table(rows=1, cols=6)
    table.style = 'Table Grid'
    headers = ['Дата', 'Тип', 'Звание', 'ФИО', 'Описание', 'Вес']
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        for p in cell.paragraphs:
            for r in p.runs:
                r.bold = True

    for rec in records:
        cells = table.add_row().cells
        cells[0].text = rec['event_date'] or ''
        cells[1].text = 'Поощрение' if rec['record_type'] == 'encouragement' else 'Взыскание'
        cells[2].text = rec['rank'] or ''
        cells[3].text = rec['full_name'] or ''
        cells[4].text = rec['description'] or ''
        cells[5].text = str(rec['weight'] or 0)

    out_path = os.path.join(app.config['UPLOAD_FOLDER'], 'report.docx')
    doc.save(out_path)
    return send_file(out_path, as_attachment=True,
                     download_name=f'Выписка_{date_from or "all"}_{date_to or "all"}.docx')


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)