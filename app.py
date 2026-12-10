import os
import io
import base64
import logging
from functools import wraps
from logging.handlers import RotatingFileHandler
import requests
import pandas as pd
from datetime import datetime, timezone, timedelta
from docx import Document
from sqlalchemy import text

try:
    import pymupdf as fitz  # Новое имя (PyMuPDF >= 1.24)
except ImportError:
    try:
        import fitz  # Старое имя (PyMuPDF < 1.24)
    except ImportError:
        fitz = None

from flask import (
    Flask, render_template, request, redirect, url_for, session, flash,
    send_file, send_from_directory, jsonify, make_response,
)
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename

from config import Config

app = Flask(__name__)
app.config.from_object(Config)

KEMEROVO_TZ = timezone(timedelta(hours=7))

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
db = SQLAlchemy(app)

# Хэш админ-пароля строим из обязательного секрета (см. config.py)
ADMIN_PASSWORD_HASH = generate_password_hash(Config.ADMIN_PASSWORD)

# Ключ для приёма заявок со сторонних сайтов
API_KEY = getattr(Config, 'EXTERNAL_API_KEY', '') or os.environ.get('EXTERNAL_API_KEY', '')

if not app.debug:
    handler = RotatingFileHandler(
        'app.log', maxBytes=1_000_000, backupCount=5, encoding='utf-8'
    )
    handler.setFormatter(logging.Formatter('%(asctime)s [%(levelname)s] %(message)s'))
    handler.setLevel(logging.INFO)
    app.logger.addHandler(handler)
    app.logger.setLevel(logging.INFO)

REGULATIONS_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), 'Положение онлайн Турнир.pdf'
)


# ==================== ЗАЩИТА ОТ КЭШИРОВАНИЯ ====================

def no_cache(f):
    """Запрещает браузеру кэшировать ответ (для защищённых страниц)."""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        response = make_response(f(*args, **kwargs))
        response.headers['Cache-Control'] = (
            'no-store, no-cache, must-revalidate, max-age=0, '
            'post-check=0, pre-check=0'
        )
        response.headers['Pragma'] = 'no-cache'
        response.headers['Expires'] = '0'
        return response
    return decorated_function


# ==================== ЗАЩИТА АДМИН-МАРШРУТОВ ====================

def admin_required(f):
    """Декоратор для защиты административных маршрутов."""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get('admin'):
            if request.is_json or request.headers.get('Accept') == 'application/json':
                return jsonify({
                    'error': 'unauthorized',
                    'message': 'Требуется авторизация администратора',
                }), 401
            return redirect(url_for('admin_login'))
        return f(*args, **kwargs)
    return decorated_function


# ==================== ВОЗРАСТ ====================

def calculate_age(dob_str):
    if not dob_str:
        return None
    for fmt in ('%d.%m.%Y', '%Y-%m-%d'):
        try:
            dob = datetime.strptime(dob_str, fmt).date()
            today = datetime.now(KEMEROVO_TZ).date()
            age = today.year - dob.year - (
                    (today.month, today.day) < (dob.month, dob.day)
            )
            return age if age >= 0 else None
        except ValueError:
            continue
    return None


def plural_years(n):
    if n is None:
        return ''
    n = abs(int(n))
    if n % 10 == 1 and n % 100 != 11:
        return f'{n} год'
    if 2 <= n % 10 <= 4 and not (12 <= n % 100 <= 14):
        return f'{n} года'
    return f'{n} лет'


def age_category(age):
    if age is None:
        return ''
    if age <= 17:
        return 'До 18'
    if 18 <= age <= 25:
        return '18–25'
    if 26 <= age <= 35:
        return '26–35'
    if 36 <= age <= 50:
        return '36–50'
    return '51+'


def is_minor(age):
    return age is not None and 16 <= age <= 17


app.jinja_env.globals['calculate_age'] = calculate_age
app.jinja_env.globals['plural_years'] = plural_years
app.jinja_env.globals['age_category'] = age_category
app.jinja_env.globals['is_minor'] = is_minor


# ==================== ЧТЕНИЕ ПОЛОЖЕНИЯ ====================

def pdf_to_images(pdf_path, zoom=1.5):
    if fitz is None:
        return None
    doc = fitz.open(pdf_path)
    images = []
    matrix = fitz.Matrix(zoom, zoom)
    for page in doc:
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        png_bytes = pix.tobytes("png")
        b64 = base64.b64encode(png_bytes).decode('ascii')
        images.append(f"data:image/png;base64,{b64}")
    doc.close()
    return images


def load_regulations_blocks():
    if not os.path.exists(REGULATIONS_PATH):
        return [{'type': 'p', 'text': 'Файл Положения не найден на сервере.'}]
    ext = os.path.splitext(REGULATIONS_PATH)[1].lower()
    if ext == '.pdf':
        if fitz is None:
            return [{'type': 'p',
                     'text': 'Для отображения PDF установите PyMuPDF: pip install PyMuPDF.'}]
        try:
            images = pdf_to_images(REGULATIONS_PATH)
            if not images:
                return [{'type': 'p', 'text': 'Не удалось отрендерить PDF.'}]
            return [{'type': 'pdf_page', 'src': img} for img in images]
        except Exception as e:
            app.logger.warning(f'Не удалось отрендерить PDF: {e}')
            return [{'type': 'p', 'text': 'Не удалось загрузить Положение.'}]
    if ext == '.docx':
        try:
            doc = Document(REGULATIONS_PATH)
            blocks = []
            is_first_table = True
            for element in doc.element.body:
                if element.tag.endswith('p'):
                    text = "".join(
                        node.text for node in element.iter()
                        if node.tag.endswith('t') and node.text
                    ).strip()
                    if text:
                        blocks.append({'type': 'p', 'text': text})
                elif element.tag.endswith('tbl') and is_first_table:
                    table = doc.tables[0]
                    header_data = []
                    for row in table.rows:
                        row_cells = []
                        for cell in row.cells:
                            cell_text = " ".join(
                                p.text.strip() for p in cell.paragraphs if p.text.strip()
                            )
                            row_cells.append(cell_text)
                        if any(row_cells):
                            header_data.append(row_cells)
                    if header_data:
                        blocks.append({'type': 'table', 'data': header_data})
                    is_first_table = False
            return blocks
        except Exception as e:
            app.logger.warning(f'Не удалось прочитать DOCX: {e}')
            return [{'type': 'p', 'text': 'Не удалось загрузить текст Положения.'}]
    return [{'type': 'p', 'text': 'Неподдерживаемый формат.'}]


def get_kemerovo_time_from_metrika():
    fallback = datetime.now(timezone.utc).astimezone(KEMEROVO_TZ)
    token = Config.YANDEX_METRIKA_TOKEN
    counter = Config.YANDEX_METRIKA_COUNTER_ID
    if not token or not counter:
        return fallback
    try:
        url = 'https://api-metrika.yandex.net/stat/v1/data/bytime'
        params = {
            'ids': counter,
            'metrics': 'ym:s:visits',
            'date1': 'today', 'date2': 'today',
            'group': 'hour', 'timezone': '+07:00', 'accuracy': 'full',
        }
        headers = {'Authorization': f'OAuth {token}'}
        resp = requests.get(url, params=params, headers=headers, timeout=5)
        resp.raise_for_status()
        data = resp.json()
        intervals = data.get('time_intervals') or []
        if intervals:
            last_start = intervals[-1][0]
            dt = datetime.strptime(last_start, '%Y-%m-%d %H:%M:%S')
            return dt.replace(tzinfo=KEMEROVO_TZ)
    except Exception as e:
        app.logger.warning(f'Метрика недоступна, берём локальное время: {e}')
    return fallback


def kemerovo_now():
    return get_kemerovo_time_from_metrika()


# ==================== МОДЕЛИ ====================

class Team(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(150), nullable=False)
    reg_type = db.Column(db.String(50), default='Командная')
    admin_comment = db.Column(db.Text, nullable=True)
    created_at = db.Column(db.DateTime, default=kemerovo_now)
    participants = db.relationship(
        'Participant', backref='team', lazy=True, cascade="all, delete-orphan"
    )


class Participant(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    team_id = db.Column(db.Integer, db.ForeignKey('team.id'), nullable=False)
    is_captain = db.Column(db.Boolean, default=False)
    full_name = db.Column(db.String(150), nullable=False)
    dob = db.Column(db.String(20), nullable=False)
    phone = db.Column(db.String(20), nullable=False)
    city = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(100), nullable=False)
    has_disability = db.Column(db.String(10), nullable=False)
    disability_category = db.Column(db.String(100), nullable=True)
    disability_proof_file = db.Column(db.String(200), nullable=True)
    is_svo = db.Column(db.String(10), nullable=False, default='Нет')
    svo_proof_file = db.Column(db.String(200), nullable=True)
    is_minor_consent = db.Column(db.Boolean, default=False)
    agrees_pd = db.Column(db.Boolean, default=False)
    agrees_pd_at = db.Column(db.DateTime, nullable=True)
    agrees_confirmations = db.Column(db.Boolean, default=False)
    agrees_confirmations_at = db.Column(db.DateTime, nullable=True)
    agrees_rules = db.Column(db.Boolean, default=False)
    agrees_rules_at = db.Column(db.DateTime, nullable=True)
    consent_ip = db.Column(db.String(45), nullable=True)


BAD_WORDS = ['плохое_слово1', 'плохое_слово2']


def contains_bad_words(text):
    text_lower = text.lower()
    return any(word in text_lower for word in BAD_WORDS)


def get_client_ip():
    if request.headers.get('X-Forwarded-For'):
        return request.headers.get('X-Forwarded-For').split(',')[0].strip()
    return request.remote_addr


def get_captain_index():
    raw = request.form.get('captain_index', '1')
    try:
        idx = int(raw)
        if idx < 1:
            return 1
        return idx
    except (TypeError, ValueError):
        return 1


# ==================== ПЕРЕНУМЕРАЦИЯ ID ====================

def renumber_all_ids():
    try:
        db.session.execute(text("PRAGMA foreign_keys=OFF"))

        db.session.execute(text("""
            CREATE TABLE team_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name VARCHAR(150) NOT NULL,
                reg_type VARCHAR(50),
                admin_comment TEXT,
                created_at DATETIME
            )
        """))

        teams = db.session.execute(
            text("SELECT id, name, reg_type, admin_comment, created_at FROM team ORDER BY id")
        ).fetchall()

        team_id_map = {}
        for new_id, row in enumerate(teams, start=1):
            team_id_map[row[0]] = new_id
            db.session.execute(
                text("""INSERT INTO team_new (id, name, reg_type, admin_comment, created_at)
                        VALUES (:id, :name, :rt, :ac, :ca)"""),
                {"id": new_id, "name": row[1], "rt": row[2], "ac": row[3], "ca": row[4]}
            )

        db.session.execute(text("DROP TABLE team"))
        db.session.execute(text("ALTER TABLE team_new RENAME TO team"))

        db.session.execute(text("""
            CREATE TABLE participant_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                team_id INTEGER NOT NULL,
                is_captain BOOLEAN,
                full_name VARCHAR(150) NOT NULL,
                dob VARCHAR(20) NOT NULL,
                phone VARCHAR(20) NOT NULL,
                city VARCHAR(100) NOT NULL,
                email VARCHAR(100) NOT NULL,
                has_disability VARCHAR(10) NOT NULL,
                disability_category VARCHAR(100),
                disability_proof_file VARCHAR(200),
                is_svo VARCHAR(10) NOT NULL,
                svo_proof_file VARCHAR(200),
                is_minor_consent BOOLEAN,
                agrees_pd BOOLEAN,
                agrees_pd_at DATETIME,
                agrees_confirmations BOOLEAN,
                agrees_confirmations_at DATETIME,
                agrees_rules BOOLEAN,
                agrees_rules_at DATETIME,
                consent_ip VARCHAR(45),
                FOREIGN KEY(team_id) REFERENCES team (id)
            )
        """))

        participants = db.session.execute(text("""
            SELECT id, team_id, is_captain, full_name, dob, phone, city, email,
                   has_disability, disability_category, disability_proof_file,
                   is_svo, svo_proof_file, is_minor_consent, agrees_pd, agrees_pd_at,
                   agrees_confirmations, agrees_confirmations_at, agrees_rules, agrees_rules_at,
                   consent_ip
            FROM participant ORDER BY id
        """)).fetchall()

        for new_id, row in enumerate(participants, start=1):
            old_team_id = row[1]
            new_team_id = team_id_map.get(old_team_id)
            if new_team_id is None:
                continue

            db.session.execute(text("""
                INSERT INTO participant_new
                (id, team_id, is_captain, full_name, dob, phone, city, email,
                 has_disability, disability_category, disability_proof_file,
                 is_svo, svo_proof_file, is_minor_consent, agrees_pd, agrees_pd_at,
                 agrees_confirmations, agrees_confirmations_at, agrees_rules, agrees_rules_at,
                 consent_ip)
                VALUES (:id, :tid, :cap, :fn, :dob, :ph, :city, :em,
                        :hd, :dc, :dpf, :svo, :spf, :mc, :apd, :apdat,
                        :ac, :acat, :ar, :arat, :ip)
            """), {
                "id": new_id, "tid": new_team_id,
                "cap": row[2], "fn": row[3], "dob": row[4], "ph": row[5],
                "city": row[6], "em": row[7], "hd": row[8], "dc": row[9],
                "dpf": row[10], "svo": row[11], "spf": row[12], "mc": row[13],
                "apd": row[14], "apdat": row[15], "ac": row[16], "acat": row[17],
                "ar": row[18], "arat": row[19], "ip": row[20]
            })

        db.session.execute(text("DROP TABLE participant"))
        db.session.execute(text("ALTER TABLE participant_new RENAME TO participant"))

        db.session.commit()
        db.session.expire_all()

    except Exception:
        db.session.rollback()
        raise
    finally:
        try:
            db.session.execute(text("PRAGMA foreign_keys=ON"))
        except Exception:
            pass


# ==================== МАРШРУТЫ ====================

@app.route('/')
def index():
    return render_template(
        'index.html', regulations=load_regulations_blocks(), edit_team=None
    )


@app.route('/edit/<int:team_id>')
@admin_required
@no_cache
def edit_team_index(team_id):
    team = Team.query.get_or_404(team_id)

    edit_team = {
        'id': team.id,
        'name': team.name,
        'reg_type': team.reg_type,
        'admin_comment': team.admin_comment or '',
        'participants': [{
            'id': p.id,
            'is_captain': p.is_captain,
            'full_name': p.full_name,
            'dob': p.dob,
            'phone': p.phone,
            'city': p.city,
            'email': p.email,
            'has_disability': p.has_disability,
            'disability_category': p.disability_category or '',
            'disability_proof_file': p.disability_proof_file or '',
            'is_svo': p.is_svo,
            'svo_proof_file': p.svo_proof_file or '',
            'is_minor_consent': p.is_minor_consent,
        } for p in team.participants]
    }

    return render_template(
        'index.html',
        regulations=load_regulations_blocks(),
        edit_team=edit_team
    )


@app.route('/edit/<int:team_id>/submit', methods=['POST'])
@admin_required
@no_cache
def edit_team_submit(team_id):
    team = Team.query.get_or_404(team_id)

    team.name = request.form.get('team_name', team.name).strip()
    reg_type = request.form.get('reg_type', team.reg_type)
    if reg_type in ('Командная', 'Индивидуальная'):
        team.reg_type = reg_type
    team.admin_comment = request.form.get('admin_comment', '').strip()

    captain_index = get_captain_index()
    if reg_type == 'Индивидуальная':
        captain_index = 1

    participants_data = {}
    for key, value in request.form.items():
        if key.startswith('participant_'):
            parts = key.split('_')
            idx = parts[1]
            field = '_'.join(parts[2:])
            participants_data.setdefault(idx, {})[field] = value

    kept_ids = set()
    for idx, data in participants_data.items():
        pid = (data.get('id') or '').strip()
        if pid:
            kept_ids.add(pid)

    for p in list(team.participants):
        if str(p.id) not in kept_ids:
            for f in (p.disability_proof_file, p.svo_proof_file):
                if f:
                    path = os.path.join(app.config['UPLOAD_FOLDER'], f)
                    if os.path.exists(path):
                        os.remove(path)
            db.session.delete(p)

    db.session.flush()

    now = kemerovo_now()
    client_ip = get_client_ip()

    for idx, data in participants_data.items():
        pid = (data.get('id') or '').strip()
        p = Participant.query.get(int(pid)) if pid.isdigit() else None
        if not p or p.team_id != team.id:
            p = Participant(team_id=team.id)

        dis_file = request.files.get(f'participant_{idx}_disability_proof')
        if dis_file and dis_file.filename:
            if p.disability_proof_file:
                old = os.path.join(app.config['UPLOAD_FOLDER'], p.disability_proof_file)
                if os.path.exists(old):
                    os.remove(old)
            fn = secure_filename(f"team{team.id}_p{idx}_dis_{dis_file.filename}")
            dis_file.save(os.path.join(app.config['UPLOAD_FOLDER'], fn))
            p.disability_proof_file = fn

        svo_file = request.files.get(f'participant_{idx}_svo_proof')
        if svo_file and svo_file.filename:
            if p.svo_proof_file:
                old = os.path.join(app.config['UPLOAD_FOLDER'], p.svo_proof_file)
                if os.path.exists(old):
                    os.remove(old)
            fn = secure_filename(f"team{team.id}_p{idx}_svo_{svo_file.filename}")
            svo_file.save(os.path.join(app.config['UPLOAD_FOLDER'], fn))
            p.svo_proof_file = fn

        raw_dob = data.get('dob', '')
        formatted_dob = raw_dob
        if raw_dob and len(raw_dob) == 10:
            try:
                formatted_dob = datetime.strptime(raw_dob, '%Y-%m-%d').strftime('%d.%m.%Y')
            except ValueError:
                pass

        try:
            idx_int = int(idx)
        except (TypeError, ValueError):
            idx_int = -1
        p.is_captain = (idx_int == captain_index)

        p.full_name = data.get('full_name', '').strip()
        p.dob = formatted_dob
        p.phone = data.get('phone', '').strip()
        p.city = data.get('city', '').strip()
        p.email = data.get('email', '').strip()
        p.has_disability = data.get('has_disability', 'Нет')
        p.disability_category = data.get('disability_category', '')
        p.is_svo = data.get('is_svo', 'Нет')
        p.is_minor_consent = (data.get('is_minor_consent') == 'on')

        agrees_pd = data.get('agrees_pd') == 'on'
        agrees_conf = data.get('agrees_confirmations') == 'on'
        agrees_rules = data.get('agrees_rules') == 'on'
        p.agrees_pd = agrees_pd
        p.agrees_pd_at = (p.agrees_pd_at or (now if agrees_pd else None))
        p.agrees_confirmations = agrees_conf
        p.agrees_confirmations_at = (p.agrees_confirmations_at or (now if agrees_conf else None))
        p.agrees_rules = agrees_rules
        p.agrees_rules_at = (p.agrees_rules_at or (now if agrees_rules else None))
        p.consent_ip = client_ip

        db.session.add(p)

    try:
        db.session.commit()
        flash('Заявка успешно обновлена.', 'success')
        return redirect(url_for('admin_dashboard'))
    except Exception as e:
        db.session.rollback()
        app.logger.exception('Ошибка сохранения изменений')
        flash(f'Ошибка при сохранении: {str(e)}', 'error')
        return redirect(url_for('edit_team_index', team_id=team.id))


@app.route('/download-regulations')
def download_regulations():
    if not os.path.exists(REGULATIONS_PATH):
        flash('Файл Положения не найден на сервере.', 'error')
        return redirect(url_for('index'))
    ext = os.path.splitext(REGULATIONS_PATH)[1].lower()
    mime = ('application/pdf' if ext == '.pdf'
            else 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
    download_name = f'Положение_о_турнире_Мир_Танков{ext}'
    return send_file(REGULATIONS_PATH, mimetype=mime, as_attachment=True,
                     download_name=download_name)


@app.route('/view-regulations')
def view_regulations():
    if not os.path.exists(REGULATIONS_PATH):
        flash('Файл Положения не найден на сервере.', 'error')
        return redirect(url_for('index'))
    ext = os.path.splitext(REGULATIONS_PATH)[1].lower()
    mime = ('application/pdf' if ext == '.pdf'
            else 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
    return send_file(REGULATIONS_PATH, mimetype=mime, as_attachment=False)


# ==================== ВАЛИДАЦИЯ ====================

def validate_participant_data(data, idx, files):
    errors = []
    cleaned = {}

    full_name = (data.get('full_name') or '').strip()
    if not full_name:
        errors.append(f'Участник {idx}: не указано ФИО.')
    elif len(full_name.split()) != 3:
        errors.append(f'Участник {idx}: ФИО должно состоять ровно из 3 слов.')

    dob_raw = (data.get('dob') or '').strip()
    age = None
    if not dob_raw:
        errors.append(f'Участник {idx}: не указана дата рождения.')
    else:
        age = calculate_age(dob_raw)
        if age is None:
            errors.append(f'Участник {idx}: некорректная дата рождения.')
        elif age < 16:
            errors.append(f'Участник {idx}: возраст менее 16 лет.')
        elif age > 99:
            errors.append(f'Участник {idx}: возраст более 99 лет.')
    cleaned['age'] = age

    if not (data.get('phone') or '').strip():
        errors.append(f'Участник {idx}: не указан телефон.')
    if not (data.get('city') or '').strip():
        errors.append(f'Участник {idx}: не указан город.')
    email = (data.get('email') or '').strip()
    if '@' not in email:
        errors.append(f'Участник {idx}: некорректный email.')

    has_dis = data.get('has_disability', 'Нет') == 'Да'
    if has_dis:
        if not (data.get('disability_category') or '').strip():
            errors.append(f'Участник {idx}: при инвалидности нужна категория.')
        f = files.get(f'participant_{idx}_disability_proof')
        pid = data.get('id')
        if not (f and f.filename):
            if pid and pid.isdigit():
                existing_p = Participant.query.get(int(pid))
                if not (existing_p and existing_p.disability_proof_file):
                    errors.append(f'Участник {idx}: нужен документ, подтверждающий инвалидность.')
            else:
                errors.append(f'Участник {idx}: нужен документ, подтверждающий инвалидность.')

    is_svo = data.get('is_svo', 'Нет') == 'Да'
    if is_svo:
        f = files.get(f'participant_{idx}_svo_proof')
        pid = data.get('id')
        if not (f and f.filename):
            if pid and pid.isdigit():
                existing_p = Participant.query.get(int(pid))
                if not (existing_p and existing_p.svo_proof_file):
                    errors.append(f'Участник {idx}: нужен документ, подтверждающий статус СВО.')
            else:
                errors.append(f'Участник {idx}: нужен документ, подтверждающий статус СВО.')

    if age is not None and 16 <= age <= 17:
        if data.get('is_minor_consent') != 'on':
            errors.append(f'Участник {idx}: для 16–17 лет нужно согласие законного представителя.')

    return errors, cleaned


@app.route('/submit', methods=['POST'])
def submit():
    team_name = request.form.get('team_name', 'Индивидуальный участник').strip()
    reg_type = request.form.get('reg_type', 'Командная')

    if reg_type == 'Командная' and contains_bad_words(team_name):
        flash('Название команды содержит недопустимые слова.', 'error')
        return redirect(url_for('index'))

    captain_index = get_captain_index()
    if reg_type == 'Индивидуальная':
        captain_index = 1

    participants_data = {}
    for key, value in request.form.items():
        if key.startswith('participant_'):
            parts = key.split('_')
            idx = parts[1]
            field = '_'.join(parts[2:])
            participants_data.setdefault(idx, {})[field] = value

    participants_data = {
        k: v for k, v in participants_data.items()
        if (v.get('full_name') or '').strip()
    }
    if not participants_data:
        flash('Не заполнен ни один участник.', 'error')
        return redirect(url_for('index'))

    all_errors = []
    for idx, data in participants_data.items():
        errs, _ = validate_participant_data(data, idx, request.files)
        all_errors.extend(errs)
    if all_errors:
        for e in all_errors:
            flash(e, 'error')
        return redirect(url_for('index'))

    client_ip = get_client_ip()
    now = kemerovo_now()

    new_team = Team(name=team_name, reg_type=reg_type)
    db.session.add(new_team)
    db.session.flush()

    for idx, data in participants_data.items():
        dis_file = request.files.get(f'participant_{idx}_disability_proof')
        dis_filename = None
        if dis_file and dis_file.filename:
            dis_filename = secure_filename(f"team{new_team.id}_p{idx}_dis_{dis_file.filename}")
            dis_file.save(os.path.join(app.config['UPLOAD_FOLDER'], dis_filename))

        svo_file = request.files.get(f'participant_{idx}_svo_proof')
        svo_filename = None
        if svo_file and svo_file.filename:
            svo_filename = secure_filename(f"team{new_team.id}_p{idx}_svo_{svo_file.filename}")
            svo_file.save(os.path.join(app.config['UPLOAD_FOLDER'], svo_filename))

        raw_dob = data.get('dob', '')
        formatted_dob = raw_dob
        if raw_dob and len(raw_dob) == 10:
            try:
                formatted_dob = datetime.strptime(raw_dob, '%Y-%m-%d').strftime('%d.%m.%Y')
            except ValueError:
                formatted_dob = raw_dob

        agrees_pd = data.get('agrees_pd') == 'on'
        agrees_conf = data.get('agrees_confirmations') == 'on'
        agrees_rules = data.get('agrees_rules') == 'on'

        try:
            idx_int = int(idx)
        except (TypeError, ValueError):
            idx_int = -1
        is_captain = (idx_int == captain_index)

        p = Participant(
            team_id=new_team.id,
            is_captain=is_captain,
            full_name=data.get('full_name', '').strip(),
            dob=formatted_dob,
            phone=data.get('phone', '').strip(),
            city=data.get('city', '').strip(),
            email=data.get('email', '').strip(),
            has_disability=data.get('has_disability', 'Нет'),
            disability_category=data.get('disability_category', ''),
            disability_proof_file=dis_filename,
            is_svo=data.get('is_svo', 'Нет'),
            svo_proof_file=svo_filename,
            is_minor_consent=(data.get('is_minor_consent') == 'on'),
            agrees_pd=agrees_pd, agrees_pd_at=(now if agrees_pd else None),
            agrees_confirmations=agrees_conf, agrees_confirmations_at=(now if agrees_conf else None),
            agrees_rules=agrees_rules, agrees_rules_at=(now if agrees_rules else None),
            consent_ip=client_ip
        )
        db.session.add(p)

    try:
        db.session.commit()
        app.logger.info(f'Новая заявка #{new_team.id} "{new_team.name}" от IP {client_ip}')
        flash('Заявка успешно отправлена! Мы свяжемся с вами.', 'success')
        return redirect(url_for('index'))
    except Exception as e:
        db.session.rollback()
        app.logger.exception('Ошибка сохранения заявки')
        flash(f'Ошибка при сохранении: {str(e)}', 'error')
        return redirect(url_for('index'))


@app.route('/admin', methods=['GET', 'POST'])
@no_cache
def admin_login():
    if session.get('admin'):
        return redirect(url_for('admin_dashboard'))
    if request.method == 'POST':
        if check_password_hash(ADMIN_PASSWORD_HASH, request.form.get('password')):
            session['admin'] = True
            session.permanent = True
            app.logger.info(f'Вход в админку с IP {get_client_ip()}')
            return redirect(url_for('admin_dashboard'))
        app.logger.warning(f'Неудачный вход в админку с IP {get_client_ip()}')
        flash('Неверный пароль', 'error')
    return render_template('admin_login.html')


@app.route('/admin/dashboard')
@admin_required
@no_cache
def admin_dashboard():
    teams = Team.query.order_by(Team.created_at.desc()).all()

    total_participants = sum(len(t.participants) for t in teams)
    svo_count = sum(1 for t in teams for p in t.participants if p.is_svo == 'Да')
    dis_count = sum(1 for t in teams for p in t.participants if p.has_disability == 'Да')
    minor_count = sum(
        1 for t in teams for p in t.participants
        if is_minor(calculate_age(p.dob))
    )

    cities = {}
    for t in teams:
        for p in t.participants:
            cities[p.city] = cities.get(p.city, 0) + 1
    cities_top = sorted(cities.items(), key=lambda x: -x[1])[:10]

    age_groups = {}
    for t in teams:
        for p in t.participants:
            cat = age_category(calculate_age(p.dob))
            if cat:
                age_groups[cat] = age_groups.get(cat, 0) + 1

    individual_teams = [t for t in teams if t.reg_type == 'Индивидуальная']
    individual_participants = []
    for t in individual_teams:
        for p in t.participants:
            individual_participants.append({
                'participant_id': p.id,
                'team_id': t.id,
                'team_name': t.name,
                'full_name': p.full_name,
                'dob': p.dob,
                'age': calculate_age(p.dob),
                'city': p.city,
                'phone': p.phone,
                'email': p.email,
                'has_disability': p.has_disability,
                'is_svo': p.is_svo,
                'is_captain': p.is_captain,
            })
    individual_participants.sort(key=lambda x: (x['team_name'] or '', x['full_name'] or ''))

    stats = {
        'teams': len(teams),
        'participants': total_participants,
        'svo': svo_count,
        'disability': dis_count,
        'minors': minor_count,
        'cities': cities_top,
        'age_groups': age_groups,
    }
    return render_template(
        'admin_dashboard.html',
        teams=teams,
        stats=stats,
        individual_participants=individual_participants,
    )


@app.route('/admin/api/check-auth')
@admin_required
@no_cache
def api_check_auth():
    return jsonify({'authorized': True})


# ==================== ОБЪЕДИНЕНИЕ ИНДИВИДУАЛЬНЫХ УЧАСТНИКОВ В КОМАНДЫ ====================

@app.route('/admin/api/merge-individuals', methods=['POST'])
@admin_required
@no_cache
def api_merge_individuals():
    data = request.get_json(silent=True) or {}
    participant_ids_raw = data.get('participant_ids') or []
    team_size = data.get('team_size', 5)
    team_name_pattern = (data.get('team_name_pattern') or 'Сборная {n}').strip()
    make_first_captain = bool(data.get('make_first_captain', True))

    try:
        team_size = int(team_size)
    except (TypeError, ValueError):
        return jsonify({'error': 'Некорректный размер команды'}), 400

    if team_size < 2 or team_size > 20:
        return jsonify({'error': 'Размер команды должен быть от 2 до 20 человек'}), 400

    pids = []
    for x in participant_ids_raw:
        try:
            pids.append(int(x))
        except (TypeError, ValueError):
            continue
    pids = list(dict.fromkeys(pids))

    if not pids:
        return jsonify({'error': 'Не выбрано ни одного участника'}), 400

    participants = Participant.query.filter(Participant.id.in_(pids)).all()
    by_id = {p.id: p for p in participants}

    missing = [pid for pid in pids if pid not in by_id]
    if missing:
        return jsonify({'error': f'Не найдены участники: {missing}'}), 400

    from collections import defaultdict
    by_team = defaultdict(list)
    for pid in pids:
        p = by_id[pid]
        t = Team.query.get(p.team_id)
        if not t or t.reg_type != 'Индивидуальная':
            return jsonify({
                'error': (
                    f'Участник {p.full_name} (ID {p.id}) не является '
                    f'индивидуальным участником (тип заявки: '
                    f'{t.reg_type if t else "не найдена"})'
                )
            }), 400
        by_team[t.id].append(p)

    ordered = [by_id[pid] for pid in pids]
    groups = [ordered[i:i + team_size] for i in range(0, len(ordered), team_size)]

    created_teams = []
    skipped = []
    try:
        for gi, group in enumerate(groups, start=1):
            team_name = team_name_pattern.replace('{n}', str(gi)).strip() or f'Сборная {gi}'
            if contains_bad_words(team_name):
                skipped.append({'group': gi, 'reason': 'Название команды содержит недопустимые слова'})
                continue

            new_team = Team(
                name=team_name,
                reg_type='Командная',
                created_at=kemerovo_now(),
            )
            db.session.add(new_team)
            db.session.flush()

            for idx_in_group, p in enumerate(group, start=1):
                p.team_id = new_team.id
                p.is_captain = bool(make_first_captain and idx_in_group == 1)
                db.session.add(p)

            created_teams.append({
                'id': new_team.id,
                'name': new_team.name,
                'size': len(group),
                'participant_ids': [p.id for p in group],
            })

        db.session.flush()

        old_team_ids = set(by_team.keys())
        removed_empty = []
        for tid in old_team_ids:
            old_team = Team.query.get(tid)
            if not old_team:
                continue
            remaining = Participant.query.filter_by(team_id=tid).count()
            if remaining == 0:
                for p_old in Participant.query.filter_by(team_id=tid).all():
                    for f in (p_old.disability_proof_file, p_old.svo_proof_file):
                        if f:
                            path = os.path.join(app.config['UPLOAD_FOLDER'], f)
                            if os.path.exists(path):
                                os.remove(path)
                db.session.delete(old_team)
                removed_empty.append(tid)

        db.session.commit()

        try:
            renumber_all_ids()
        except Exception as e:
            app.logger.warning(f'Ошибка перенумерации после объединения: {e}')

        app.logger.info(
            f'Объединение индивидуальных участников: создано команд {len(created_teams)}, '
            f'участников {len(ordered)}, удалено пустых индивидуальных заявок {len(removed_empty)}'
        )

        return jsonify({
            'success': True,
            'created_teams': len(created_teams),
            'total_participants': len(ordered),
            'removed_empty_individual_teams': len(removed_empty),
            'skipped': skipped,
        })

    except Exception as e:
        db.session.rollback()
        app.logger.exception('Ошибка объединения индивидуальных участников')
        return jsonify({'error': str(e)}), 500


# ==================== AJAX: УДАЛЕНИЕ ЗАЯВКИ ====================

@app.route('/admin/api/team/<int:team_id>/delete', methods=['POST'])
@admin_required
@no_cache
def api_delete_team(team_id):
    team = Team.query.get_or_404(team_id)

    for p in team.participants:
        for f in (p.disability_proof_file, p.svo_proof_file):
            if f:
                path = os.path.join(app.config['UPLOAD_FOLDER'], f)
                if os.path.exists(path):
                    os.remove(path)

    db.session.delete(team)
    db.session.commit()

    try:
        renumber_all_ids()
    except Exception as e:
        app.logger.warning(f'Ошибка перенумерации: {e}')

    return jsonify({'success': True})


# ==================== AJAX: УДАЛЕНИЕ ОДНОГО УЧАСТНИКА ====================

@app.route('/admin/api/participant/<int:pid>/delete', methods=['POST'])
@admin_required
@no_cache
def api_delete_participant(pid):
    p = Participant.query.get_or_404(pid)

    for f in (p.disability_proof_file, p.svo_proof_file):
        if f:
            path = os.path.join(app.config['UPLOAD_FOLDER'], f)
            if os.path.exists(path):
                os.remove(path)

    db.session.delete(p)
    db.session.commit()

    try:
        renumber_all_ids()
    except Exception as e:
        app.logger.warning(f'Ошибка перенумерации: {e}')

    return jsonify({'success': True})


@app.route('/admin/export')
@admin_required
@no_cache
def export_excel():
    team_ids_raw = request.args.get('ids', '')
    participant_ids_raw = request.args.get('participant_ids', '')

    def build_row(team, p):
        age = calculate_age(p.dob)
        return {
            'ID команды': team.id, 'ID участника': p.id, 'Тип регистрации': team.reg_type,
            'Название команды': team.name, 'Роль': 'Капитан' if p.is_captain else 'Участник',
            'ФИО': p.full_name, 'Дата рождения': p.dob,
            'Возраст': age if age is not None else '',
            'Возрастная группа': age_category(age),
            'Несовершеннолетний (16–17)': 'Да' if is_minor(age) else 'Нет',
            'Телефон': p.phone, 'Город': p.city, 'Email': p.email,
            'Инвалидность': p.has_disability,
            'Категория инвалидности': p.disability_category or '-',
            'Документ инвалидности': p.disability_proof_file or 'Нет',
            'Ветеран СВО': p.is_svo, 'Документ СВО': p.svo_proof_file or 'Нет',
            'Согласие законного представителя': 'Да' if p.is_minor_consent else 'Нет',
            'Согласие ПД': 'Да' if p.agrees_pd else 'Нет',
            'Согласие ПД — дата': p.agrees_pd_at.strftime('%d.%m.%Y %H:%M') if p.agrees_pd_at else '-',
            'Согласие подтверждений': 'Да' if p.agrees_confirmations else 'Нет',
            'Согласие подтверждений — дата': p.agrees_confirmations_at.strftime('%d.%m.%Y %H:%M') if p.agrees_confirmations_at else '-',
            'Согласие с Положением': 'Да' if p.agrees_rules else 'Нет',
            'Согласие с Положением — дата': p.agrees_rules_at.strftime('%d.%m.%Y %H:%M') if p.agrees_rules_at else '-',
            'IP согласия': p.consent_ip or '-',
            'Дата регистрации': team.created_at.strftime('%d.%m.%Y %H:%M'),
        }

    if participant_ids_raw:
        pids = [int(x) for x in participant_ids_raw.split(',') if x.strip().isdigit()]
        participants = Participant.query.filter(Participant.id.in_(pids)).all()
        teams_set = set()
        data = []
        for p in participants:
            team = Team.query.get(p.team_id)
            teams_set.add(team.id)
            data.append(build_row(team, p))
        teams = Team.query.filter(Team.id.in_(list(teams_set))).all() if teams_set else []
    elif team_ids_raw:
        ids = [int(x) for x in team_ids_raw.split(',') if x.strip().isdigit()]
        teams = Team.query.filter(Team.id.in_(ids)).all()
        data = [build_row(team, p) for team in teams for p in team.participants]
    else:
        teams = Team.query.all()
        data = [build_row(team, p) for team in teams for p in team.participants]

    df = pd.DataFrame(data)
    if 'Возраст' in df.columns:
        df['Возраст'] = pd.to_numeric(df['Возраст'], errors='coerce').astype('Int64')

    summary_cities = {}
    summary_ages = {}
    svo_n = dis_n = minor_n = 0
    for team in teams:
        for p in team.participants:
            summary_cities[p.city] = summary_cities.get(p.city, 0) + 1
            a = calculate_age(p.dob)
            cat = age_category(a)
            if cat:
                summary_ages[cat] = summary_ages.get(cat, 0) + 1
            if p.is_svo == 'Да':
                svo_n += 1
            if p.has_disability == 'Да':
                dis_n += 1
            if is_minor(a):
                minor_n += 1

    summary_df = pd.DataFrame([
        {'Показатель': 'Всего команд', 'Значение': len(teams)},
        {'Показатель': 'Всего участников', 'Значение': sum(len(t.participants) for t in teams)},
        {'Показатель': 'Ветеранов СВО', 'Значение': svo_n},
        {'Показатель': 'С инвалидностью', 'Значение': dis_n},
        {'Показатель': 'Несовершеннолетних (16–17)', 'Значение': minor_n},
    ])

    cities_df = pd.DataFrame([
        {'Город': c, 'Участников': n}
        for c, n in sorted(summary_cities.items(), key=lambda x: -x[1])
    ])
    ages_df = pd.DataFrame([
        {'Возрастная группа': g, 'Участников': n}
        for g, n in summary_ages.items()
    ])

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Участники')
        summary_df.to_excel(writer, index=False, sheet_name='Сводка')
        cities_df.to_excel(writer, index=False, sheet_name='По городам')
        ages_df.to_excel(writer, index=False, sheet_name='По возрастам')

        from openpyxl.styles import Font, PatternFill
        from openpyxl.utils import get_column_letter

        ws = writer.sheets['Участники']
        header_fill = PatternFill(start_color='DDEBF7', end_color='DDEBF7', fill_type='solid')
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.fill = header_fill

        yellow_fill = PatternFill(start_color='FFF3CD', end_color='FFF3CD', fill_type='solid')
        bold_font = Font(bold=True)

        col_idx = {name: i + 1 for i, name in enumerate(df.columns)}
        minor_col = col_idx.get('Несовершеннолетний (16–17)')
        svo_col = col_idx.get('Ветеран СВО')

        for r_idx in range(2, len(df) + 2):
            if minor_col and ws.cell(row=r_idx, column=minor_col).value == 'Да':
                for c in range(1, len(df.columns) + 1):
                    ws.cell(row=r_idx, column=c).fill = yellow_fill
            if svo_col and ws.cell(row=r_idx, column=svo_col).value == 'Да':
                for c in range(1, len(df.columns) + 1):
                    ws.cell(row=r_idx, column=c).font = bold_font

        for col in ws.columns:
            max_len = max(
                (len(str(c.value)) for c in col if c.value is not None), default=10
            )
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 2, 50)

    output.seek(0)
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'participants_{datetime.now(KEMEROVO_TZ).strftime("%Y%m%d_%H%M")}.xlsx'
    )


@app.route('/admin/teams/bulk', methods=['POST'])
@admin_required
@no_cache
def admin_bulk_action():
    action = request.form.get('action')

    if action == 'export_selected':
        pids = request.form.getlist('participant_ids')
        pids = [int(i) for i in pids if i.isdigit()]
        if not pids:
            flash('Не выбрано ни одного участника.', 'error')
            return redirect(url_for('admin_dashboard'))
        return redirect(url_for('export_excel', participant_ids=','.join(str(i) for i in pids)))

    ids = request.form.getlist('team_ids')
    ids = [int(i) for i in ids if i.isdigit()]
    if not ids:
        flash('Не выбрано ни одной заявки.', 'error')
        return redirect(url_for('admin_dashboard'))

    teams = Team.query.filter(Team.id.in_(ids)).all()

    if action == 'export':
        return redirect(url_for('export_excel', ids=','.join(str(i) for i in ids)))
    elif action == 'delete':
        for t in teams:
            for p in t.participants:
                for f in (p.disability_proof_file, p.svo_proof_file):
                    if f:
                        path = os.path.join(app.config['UPLOAD_FOLDER'], f)
                        if os.path.exists(path):
                            os.remove(path)
            db.session.delete(t)
        db.session.commit()
        try:
            renumber_all_ids()
        except Exception as e:
            app.logger.warning(f'Ошибка перенумерации: {e}')
        flash(f'Удалено {len(teams)} заявок.', 'success')

    return redirect(url_for('admin_dashboard'))


@app.route('/admin/team/<int:team_id>/delete', methods=['POST'])
@admin_required
@no_cache
def admin_delete_team(team_id):
    team = Team.query.get_or_404(team_id)
    for p in team.participants:
        for f in (p.disability_proof_file, p.svo_proof_file):
            if f:
                path = os.path.join(app.config['UPLOAD_FOLDER'], f)
                if os.path.exists(path):
                    os.remove(path)
    db.session.delete(team)
    db.session.commit()
    try:
        renumber_all_ids()
    except Exception as e:
        app.logger.warning(f'Ошибка перенумерации: {e}')
    flash('Заявка удалена.', 'success')
    return redirect(url_for('admin_dashboard'))


@app.route('/admin/logout')
@no_cache
def logout():
    session.pop('admin', None)
    response = redirect(url_for('admin_login'))
    response.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    response.headers['Pragma'] = 'no-cache'
    response.headers['Expires'] = '0'
    return response


@app.route('/uploads/<filename>')
@admin_required
def uploaded_file(filename):
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename)


# ==================== API: ПРИЁМ ЗАЯВОК СО СТОРОННИХ САЙТОВ ====================

def _api_auth_ok(req):
    """Проверка ключа. Ключ передаётся в заголовке X-API-Key или поле api_key."""
    if not API_KEY:
        # если ключ не задан в конфиге — API отключён
        return False
    provided = req.headers.get('X-API-Key') or req.form.get('api_key') or ''
    if req.is_json:
        data = req.get_json(silent=True) or {}
        provided = provided or data.get('api_key', '')
    return provided == API_KEY


def _parse_participants_payload(req):
    """
    Достаёт список участников из запроса.
    Поддерживаются два формата:
      1) JSON: {"team_name": "...", "reg_type": "Командная", "participants": [{...}, {...}]}
      2) form-data: поля participant_1_full_name, participant_1_dob и т.д.
    Возвращает (team_name, reg_type, participants_data, files).
    """
    if req.is_json:
        payload = req.get_json(silent=True) or {}
        team_name = (payload.get('team_name') or 'Индивидуальный участник').strip()
        reg_type = payload.get('reg_type', 'Командная')
        raw_participants = payload.get('participants') or []
        participants_data = {}
        for i, p in enumerate(raw_participants, start=1):
            if not isinstance(p, dict):
                continue
            participants_data[str(i)] = {
                'full_name': p.get('full_name', ''),
                'dob': p.get('dob', ''),
                'phone': p.get('phone', ''),
                'city': p.get('city', ''),
                'email': p.get('email', ''),
                'has_disability': p.get('has_disability', 'Нет'),
                'disability_category': p.get('disability_category', ''),
                'is_svo': p.get('is_svo', 'Нет'),
                'is_minor_consent': 'on' if p.get('is_minor_consent') else '',
                'agrees_pd': 'on' if p.get('agrees_pd', True) else '',
                'agrees_confirmations': 'on' if p.get('agrees_confirmations', True) else '',
                'agrees_rules': 'on' if p.get('agrees_rules', True) else '',
            }
        return team_name, reg_type, participants_data, {}

    # form-data
    team_name = (req.form.get('team_name') or 'Индивидуальный участник').strip()
    reg_type = req.form.get('reg_type', 'Командная')
    participants_data = {}
    for key, value in req.form.items():
        if key.startswith('participant_'):
            parts = key.split('_')
            if len(parts) < 3:
                continue
            idx = parts[1]
            field = '_'.join(parts[2:])
            participants_data.setdefault(idx, {})[field] = value
    return team_name, reg_type, participants_data, req.files


@app.route('/api/external/register', methods=['POST', 'OPTIONS'])
def api_external_register():
    """
    Приём заявки со стороннего сайта.

    Пример JSON:
    {
      "api_key": "...",
      "team_name": "Танкисты",
      "reg_type": "Командная",
      "participants": [
        {"full_name": "Иванов Иван Иванович", "dob": "2000-01-01",
         "phone": "+79990000000", "city": "Кемерово", "email": "a@b.c"}
      ]
    }

    Пример form-data: participant_1_full_name=..., participant_1_dob=...
    """
    # CORS preflight
    if request.method == 'OPTIONS':
        resp = make_response('', 204)
        resp.headers['Access-Control-Allow-Origin'] = '*'
        resp.headers['Access-Control-Allow-Methods'] = 'POST, OPTIONS'
        resp.headers['Access-Control-Allow-Headers'] = 'Content-Type, X-API-Key'
        return resp

    if not _api_auth_ok(request):
        return jsonify({'error': 'unauthorized', 'message': 'Неверный или отсутствующий api_key'}), 401

    team_name, reg_type, participants_data, files = _parse_participants_payload(request)

    if reg_type not in ('Командная', 'Индивидуальная'):
        reg_type = 'Командная'

    if reg_type == 'Командная' and contains_bad_words(team_name):
        return jsonify({'error': 'bad_words', 'message': 'Название команды содержит недопустимые слова'}), 400

    if not participants_data:
        return jsonify({'error': 'empty', 'message': 'Не передан ни один участник'}), 400

    all_errors = []
    for idx, data in participants_data.items():
        errs, _ = validate_participant_data(data, idx, files)
        all_errors.extend(errs)
    if all_errors:
        return jsonify({'error': 'validation', 'details': all_errors}), 400

    client_ip = get_client_ip()
    now = kemerovo_now()

    new_team = Team(name=team_name, reg_type=reg_type)
    db.session.add(new_team)
    db.session.flush()

    created_participants = []
    for idx, data in participants_data.items():
        dis_file = files.get(f'participant_{idx}_disability_proof') if files else None
        dis_filename = None
        if dis_file and dis_file.filename:
            dis_filename = secure_filename(f"team{new_team.id}_p{idx}_dis_{dis_file.filename}")
            dis_file.save(os.path.join(app.config['UPLOAD_FOLDER'], dis_filename))

        svo_file = files.get(f'participant_{idx}_svo_proof') if files else None
        svo_filename = None
        if svo_file and svo_file.filename:
            svo_filename = secure_filename(f"team{new_team.id}_p{idx}_svo_{svo_file.filename}")
            svo_file.save(os.path.join(app.config['UPLOAD_FOLDER'], svo_filename))

        raw_dob = data.get('dob', '')
        formatted_dob = raw_dob
        if raw_dob and len(raw_dob) == 10:
            try:
                formatted_dob = datetime.strptime(raw_dob, '%Y-%m-%d').strftime('%d.%m.%Y')
            except ValueError:
                pass

        agrees_pd = data.get('agrees_pd') == 'on'
        agrees_conf = data.get('agrees_confirmations') == 'on'
        agrees_rules = data.get('agrees_rules') == 'on'

        try:
            idx_int = int(idx)
        except (TypeError, ValueError):
            idx_int = -1
        is_captain = (idx_int == 1 and reg_type == 'Командная')

        p = Participant(
            team_id=new_team.id,
            is_captain=is_captain,
            full_name=data.get('full_name', '').strip(),
            dob=formatted_dob,
            phone=data.get('phone', '').strip(),
            city=data.get('city', '').strip(),
            email=data.get('email', '').strip(),
            has_disability=data.get('has_disability', 'Нет'),
            disability_category=data.get('disability_category', ''),
            disability_proof_file=dis_filename,
            is_svo=data.get('is_svo', 'Нет'),
            svo_proof_file=svo_filename,
            is_minor_consent=(data.get('is_minor_consent') == 'on'),
            agrees_pd=agrees_pd, agrees_pd_at=(now if agrees_pd else None),
            agrees_confirmations=agrees_conf, agrees_confirmations_at=(now if agrees_conf else None),
            agrees_rules=agrees_rules, agrees_rules_at=(now if agrees_rules else None),
            consent_ip=client_ip,
        )
        db.session.add(p)
        created_participants.append(p)

    try:
        db.session.commit()
        app.logger.info(
            f'[EXTERNAL API] Заявка #{new_team.id} "{new_team.name}" '
            f'({len(created_participants)} уч.) от IP {client_ip}'
        )
        return jsonify({
            'success': True,
            'team_id': new_team.id,
            'team_name': new_team.name,
            'participants_count': len(created_participants),
            'participant_ids': [p.id for p in created_participants],
        }), 201
    except Exception as e:
        db.session.rollback()
        app.logger.exception('[EXTERNAL API] Ошибка сохранения заявки')
        return jsonify({'error': 'server_error', 'message': str(e)}), 500


if __name__ == '__main__':
    with app.app_context():
        db.create_all()
    # debug берётся из FLASK_DEBUG в .env — в проде не включать
    app.run(
        debug=app.config['DEBUG'],
        host='0.0.0.0',
        port=5001,
    )