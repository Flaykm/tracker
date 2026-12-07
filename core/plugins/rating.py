# -*- coding: utf-8 -*-
"""plugins/rating.py — вкладка «🏆 Рейтинг»: баллы банков из Excel-таблицы.

Источник — лист «Рейтинг QlikSense» XLSX-файла. Первая строка: A1 — «Банк»,
дальше названия кварталов («Осень 2026» …); ниже — банк и баллы по кварталам.
График «Количество текущих проектов ТБ» — лист «Вовлечённость и загрузка ТБ.ПР»:
таблица ищется по ячейке-заголовку «ТБ» (может стоять в любом месте листа),
проекты = «Нагрузка в качестве руководителя» + «Нагрузка в качестве участников».
Повторная строка того же ТБ не суммируется: берётся первая. Лист необязателен —
без него рейтинг работает, а второй график показывает причину.
«Таблица текущих проектов» — лист «Данные для расчета QlikSense» целиком:
первая непустая строка — заголовки, все столбцы и строки переносятся как есть
(даты -> «дд.мм.гггг»). Лист тоже необязателен.
Путь к файлу хранится в settings (ключ rating.xlsx_path), меняет его только
администратор. Относительный путь считается от каталога core/.
Файл перечитывается при изменении mtime/size; frontend опрашивает API,
пока вкладка открыта. Разметка вкладки — в tracker.html.
"""
__version__ = '1.2'
__description__ = 'Рейтинг и загрузка ТБ: баллы банков по кварталам, количество и таблица текущих проектов из XLSX'

import io
import json
import math
import os
import posixpath
import re
import secrets
import threading
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, date, time as dtime, timedelta
from pathlib import Path

from flask import request, jsonify

SHEET_NAME = 'Рейтинг QlikSense'
LOAD_SHEET = 'Вовлечённость и загрузка ТБ.ПР'
PROJECTS_SHEET = 'Данные для расчета QlikSense'
MAX_PROJECT_ROWS = 5000                # защита от огромного листа: лишние строки не отдаются
MAX_PROJECT_COLS = 100
SETTING_KEY = 'rating.xlsx_path'
DEFAULT_PATH = '../../tables/banks_by_season.xlsx'
CORE_DIR = Path(__file__).resolve().parent.parent
ALLOWED_EXT = ('.xlsx', '.xlsm')
MAX_PATH_LEN = 1024
MAX_UPLOAD = 10 * 1024 * 1024          # лимит загружаемого XLSX
MAX_XML_PART = 64 * 1024 * 1024        # защита от zip-бомбы в резервном разборе
UPLOAD_REL = 'uploads/rating/rating.xlsx'  # куда кладётся загруженный файл (от core/)
_NS_M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
_NS_R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
_NS_P = '{http://schemas.openxmlformats.org/package/2006/relationships}'

_CACHE = {'key': None, 'data': None}
_LOCK = threading.Lock()


def _resolve(path_str):
    p = Path(path_str).expanduser()
    if not p.is_absolute():
        p = CORE_DIR / p
    return p.resolve()


def _num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace('\u00a0', '').replace(' ', '').replace(',', '.')
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _norm(v):
    return re.sub(r'\s+', ' ', str(v if v is not None else '')).strip().lower().replace('ё', 'е')


class SheetMissing(ValueError):
    pass


def _rows_to_load(rows):
    """Строки листа «Вовлечённость и загрузка ТБ.ПР» -> {'rows', 'duplicates', 'error'}."""
    rows = [tuple(r or ()) for r in rows]
    hdr_i = bank_c = None
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            if _norm(v) == 'тб':
                hdr_i, bank_c = i, j
                break
        if hdr_i is not None:
            break
    if hdr_i is None:
        raise ValueError('На листе «' + LOAD_SHEET + '» нет заголовка «ТБ»')
    lead_c = member_c = None
    for j, v in enumerate(rows[hdr_i]):
        n = _norm(v)
        if lead_c is None and n.startswith('нагрузка в качестве руковод'):
            lead_c = j
        if member_c is None and n.startswith('нагрузка в качестве участ'):
            member_c = j
    if lead_c is None:
        raise ValueError('На листе «' + LOAD_SHEET + '» нет столбца «Нагрузка в качестве руководителя»')
    if member_c is None:
        raise ValueError('На листе «' + LOAD_SHEET + '» нет столбца «Нагрузка в качестве участников»')
    out, seen, dups = [], set(), []
    for r in rows[hdr_i + 1:]:
        bank = str(r[bank_c]).strip() if bank_c < len(r) and r[bank_c] is not None else ''
        if not bank:
            continue
        lead = _num(r[lead_c]) if lead_c < len(r) else None
        member = _num(r[member_c]) if member_c < len(r) else None
        if lead is None and member is None:
            continue
        if bank in seen:
            if bank not in dups:
                dups.append(bank)
            continue
        seen.add(bank)
        out.append({'bank': bank, 'lead': lead or 0.0, 'member': member or 0.0})
    return {'rows': out, 'duplicates': dups, 'error': ''}


def _col_letter(j):
    s = ''
    j += 1
    while j:
        j, r = divmod(j - 1, 26)
        s = chr(65 + r) + s
    return s


def _cell(v, date_col):
    """Значение ячейки -> JSON: число, строка или None. Даты — «дд.мм.гггг»."""
    if v is None:
        return None
    if isinstance(v, bool):
        return 'ИСТИНА' if v else 'ЛОЖЬ'
    if isinstance(v, datetime):
        if (v.hour, v.minute, v.second) == (0, 0, 0):
            return v.strftime('%d.%m.%Y')
        return v.strftime('%d.%m.%Y %H:%M')
    if isinstance(v, date):
        return v.strftime('%d.%m.%Y')
    if isinstance(v, dtime):
        return v.strftime('%H:%M')
    if isinstance(v, (int, float)):
        if isinstance(v, float) and not math.isfinite(v):
            return None
        # резервный разбор не читает стили: дата приходит серийным числом Excel
        if date_col and isinstance(v, float) and 20000 < v < 80000:
            d = datetime(1899, 12, 30) + timedelta(days=v)
            return _cell(d.replace(microsecond=0), False)
        if float(v).is_integer():
            return int(v)
        return round(float(v), 6)
    s = str(v).replace('\r\n', '\n').replace('\r', '\n').strip()
    return s or None


def _filled(v):
    return v is not None and str(v).strip() != ''


def _rows_to_projects(rows):
    """Лист «Данные для расчета QlikSense» -> {'columns', 'rows', 'total', 'error'}.
    Первая непустая строка — заголовки. Столбец попадает в таблицу, если у него
    есть заголовок или хотя бы одно значение; полностью пустые строки пропускаются."""
    rows = [tuple(r or ()) for r in rows]
    hdr_i = next((i for i, r in enumerate(rows) if any(_filled(v) for v in r)), None)
    if hdr_i is None:
        raise ValueError('Лист «' + PROJECTS_SHEET + '» пустой')
    header, body = rows[hdr_i], rows[hdr_i + 1:]
    width = max([len(header)] + [len(r) for r in body])
    used = [j for j in range(width)
            if (j < len(header) and _filled(header[j])) or any(j < len(r) and _filled(r[j]) for r in body)]
    used = used[:MAX_PROJECT_COLS]
    names = []
    for j in used:
        h = header[j] if j < len(header) else None
        names.append(re.sub(r'\s+', ' ', str(h)).strip() if _filled(h) else 'Столбец ' + _col_letter(j))
    date_cols = [_norm(n).startswith('дата') for n in names]
    out = []
    for r in body:
        cells = [_cell(r[j] if j < len(r) else None, dc) for j, dc in zip(used, date_cols)]
        if any(c is not None for c in cells):
            out.append(cells)
    return {'columns': names, 'rows': out[:MAX_PROJECT_ROWS], 'total': len(out), 'error': ''}


def _build(sheet_rows):
    """sheet_rows(name) -> строки листа. Рейтинг обязателен, листы загрузки и проектов — нет."""
    data = _rows_to_data(sheet_rows(SHEET_NAME))
    try:
        data['load'] = _rows_to_load(sheet_rows(LOAD_SHEET))
    except ValueError as e:
        data['load'] = {'rows': [], 'duplicates': [], 'error': str(e)}
    try:
        data['projects'] = _rows_to_projects(sheet_rows(PROJECTS_SHEET))
    except ValueError as e:
        data['projects'] = {'columns': [], 'rows': [], 'total': 0, 'error': str(e)}
    return data


def _rows_to_data(rows):
    """Строки листа (кортежи значений, первая — заголовок) -> {'quarters', 'rows'}."""
    it = iter(rows)
    header = next(it, None)
    if not header or not any(h is not None and str(h).strip() for h in header):
        raise ValueError('Лист «' + SHEET_NAME + '» пустой или первая строка не заполнена')
    cols = []  # (индекс колонки, название квартала)
    for i, h in enumerate(header):
        if i == 0:
            continue
        name = str(h).strip() if h is not None else ''
        if name:
            cols.append((i, name))
    if not cols:
        raise ValueError('В первой строке листа нет названий кварталов')
    out = []
    for r in it:
        if not r:
            continue
        bank = str(r[0]).strip() if r[0] is not None else ''
        if not bank:
            continue
        out.append({'bank': bank,
                    'values': [_num(r[i]) if i < len(r) else None for i, _ in cols]})
    return {'quarters': [n for _, n in cols], 'rows': out}


def _parse_openpyxl(raw):
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    try:
        def sheet_rows(name):
            for sn in wb.sheetnames:
                if _norm(sn) == _norm(name):
                    return list(wb[sn].iter_rows(values_only=True))
            raise SheetMissing('В файле нет листа «' + name + '»')
        return _build(sheet_rows)
    finally:
        wb.close()


def _col_index(ref):
    m = re.match(r'([A-Za-z]+)', ref or '')
    if not m:
        return None
    n = 0
    for ch in m.group(1).upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _row_index(ref):
    m = re.search(r'(\d+)$', ref or '')
    return int(m.group(1)) if m else None


def _xml_sheet_rows(raw, sheet_name):
    """Резервный разбор XLSX напрямую из XML (без стилей) — для книг, которые
    openpyxl не открывает (нестандартные стили/выгрузки из внешних систем)."""
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        def part(name):
            info = z.getinfo(name)
            if info.file_size > MAX_XML_PART:
                raise ValueError('Лист слишком большой')
            return ET.fromstring(z.read(info))
        names = set(z.namelist())
        wb = part('xl/workbook.xml')
        rid = None
        for sh in wb.iter(_NS_M + 'sheet'):
            if _norm(sh.get('name')) == _norm(sheet_name):
                rid = sh.get(_NS_R + 'id')
                break
        if rid is None:
            raise SheetMissing('В файле нет листа «' + sheet_name + '»')
        sheet_path = None
        shared_path = 'xl/sharedStrings.xml'
        for rel in part('xl/_rels/workbook.xml.rels').iter(_NS_P + 'Relationship'):
            tgt = rel.get('Target') or ''
            full = tgt.lstrip('/') if tgt.startswith('/') else posixpath.normpath(posixpath.join('xl', tgt))
            if rel.get('Id') == rid:
                sheet_path = full
            if (rel.get('Type') or '').endswith('/sharedStrings'):
                shared_path = full
        if not sheet_path or sheet_path not in names:
            raise ValueError('Лист «' + sheet_name + '» повреждён')
        shared = []
        if shared_path in names:
            for si in part(shared_path).iter(_NS_M + 'si'):
                # фонетические подсказки (rPh) в текст не входят
                txt = []
                for ch in si:
                    if ch.tag == _NS_M + 't':
                        txt.append(ch.text or '')
                    elif ch.tag == _NS_M + 'r':
                        txt.extend(t.text or '' for t in ch.iter(_NS_M + 't'))
                shared.append(''.join(txt))
        grid = {}
        next_row = 1
        for row in part(sheet_path).iter(_NS_M + 'row'):
            ri = int(row.get('r')) if (row.get('r') or '').isdigit() else next_row
            next_row = ri + 1
            vals, ci = {}, 0
            for c in row.findall(_NS_M + 'c'):
                col = _col_index(c.get('r'))
                if col is None:
                    col = ci
                ci = col + 1
                t = c.get('t') or 'n'
                v = c.find(_NS_M + 'v')
                vt = v.text if v is not None else None
                if t == 's':
                    val = shared[int(vt)] if vt and vt.isdigit() and int(vt) < len(shared) else None
                elif t == 'inlineStr':
                    isn = c.find(_NS_M + 'is')
                    val = ''.join(x.text or '' for x in isn.iter(_NS_M + 't')) if isn is not None else None
                elif t == 'str':
                    val = vt
                elif t in ('b', 'e'):
                    val = None
                else:
                    try:
                        val = float(vt) if vt not in (None, '') else None
                    except ValueError:
                        val = None
                vals[col] = val
            if vals:
                grid[ri] = tuple(vals.get(i) for i in range(max(vals) + 1))
        if not grid:
            raise ValueError('Лист «' + sheet_name + '» пустой')
        return [grid.get(i, ()) for i in range(1, max(grid) + 1)]


def _parse_xml(raw):
    return _build(lambda name: _xml_sheet_rows(raw, name))


def _parse(raw):
    """XLSX bytes -> {'quarters', 'rows'}. ValueError — с понятной причиной для UI."""
    if not raw:
        raise ValueError('Файл пустой')
    if raw[:4] == b'\xd0\xcf\x11\xe0':
        raise ValueError('Это не XLSX-книга: файл в старом формате .xls или защищён паролем / '
                         'меткой конфиденциальности. Откройте его в Excel и сохраните как '
                         '«Книга Excel (*.xlsx)» без пароля и шифрования')
    if raw[:2] != b'PK':
        raise ValueError('Это не XLSX-книга (похоже на CSV, HTML или текст с расширением .xlsx). '
                         'Откройте файл в Excel и сохраните как «Книга Excel (*.xlsx)»')
    first_err = None
    try:
        return _parse_openpyxl(raw)
    except ValueError:
        raise
    except Exception as e:  # ImportError, ошибки стилей и т.п. — пробуем резервный разбор
        first_err = e
        print('[rating] openpyxl не разобрал файл: %s: %s' % (type(e).__name__, e))
    try:
        return _parse_xml(raw)
    except ValueError:
        raise
    except Exception as e:
        print('[rating] резервный разбор не удался: %s: %s' % (type(e).__name__, e))
        raise ValueError('Файл повреждён или имеет неподдерживаемую структуру XLSX (%s)'
                         % type(first_err or e).__name__)


def _load(resolved):
    """Читает файл с кешем по (путь, mtime, size). Бросает ValueError с текстом для UI."""
    if resolved.suffix.lower() not in ALLOWED_EXT:
        raise ValueError('Нужен файл .xlsx')
    try:
        st = resolved.stat()
    except FileNotFoundError:
        raise ValueError('Файл таблицы не найден')
    except OSError:
        raise ValueError('Нет доступа к файлу таблицы')
    if not resolved.is_file():
        raise ValueError('Указанный путь не является файлом')
    key = (str(resolved), st.st_mtime_ns, st.st_size)
    with _LOCK:
        if _CACHE['key'] == key:
            return _CACHE['data']
    try:
        raw = resolved.read_bytes()  # копия в память: файл может быть открыт в Excel
    except OSError:
        raise ValueError('Не удалось прочитать файл таблицы (возможно, он занят)')
    data = _parse(raw)
    data['version'] = '%d-%d' % (st.st_mtime_ns, st.st_size)
    data['updated_at'] = datetime.fromtimestamp(st.st_mtime).strftime('%d.%m.%Y %H:%M')
    with _LOCK:
        _CACHE['key'] = key
        _CACHE['data'] = data
    return data


def register(app, db, hooks):
    print('[rating] v' + __version__ + ' · ' + __description__)

    @app.route('/plugins-assets/rating.js', methods=['GET'])
    def _rating_js():
        resp = app.response_class(_JS, mimetype='application/javascript')
        resp.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
        return resp

    def _user():
        try:
            from auth import current_user
            return current_user(db)
        except Exception:
            return None

    def _path_setting():
        v = (db.get_setting(SETTING_KEY, '') or '').strip()
        return v or DEFAULT_PATH

    @app.route('/api/plugins/rating/data', methods=['GET'])
    def _rating_data():
        u = _user()
        if not u:
            return jsonify({'success': False, 'error': 'auth'}), 401
        is_admin = u.get('role') == 'admin'
        path_str = _path_setting()
        out = {'success': True, 'can_edit_path': is_admin}
        if is_admin:
            out['path'] = path_str
            try:
                out['resolved_path'] = str(_resolve(path_str))
            except Exception:
                out['resolved_path'] = ''
        try:
            data = _load(_resolve(path_str))
            if request.args.get('v') and request.args.get('v') == data['version']:
                # у клиента уже эта версия файла: таблицу проектов (сотни КБ) не пересылаем
                out.update(unchanged=True, version=data['version'], updated_at=data['updated_at'])
                return jsonify(out)
            out.update(quarters=data['quarters'], rows=data['rows'], load=data.get('load'),
                       projects=data.get('projects'),
                       version=data['version'], updated_at=data['updated_at'])
        except ValueError as e:
            out.update(quarters=[], rows=[], version='', file_error=str(e))
        except Exception:
            out.update(quarters=[], rows=[], version='', file_error='Ошибка чтения таблицы')
        return jsonify(out)

    @app.route('/api/plugins/rating/path', methods=['POST'])
    def _rating_path():
        u = _user()
        if not u:
            return jsonify({'success': False, 'error': 'auth'}), 401
        if u.get('role') != 'admin':
            return jsonify({'success': False, 'error': 'Путь к таблице может менять только администратор'}), 403
        body = request.get_json(silent=True) or {}
        path_str = str(body.get('path') or '').strip().strip('"').strip()
        if not path_str:
            return jsonify({'success': False, 'error': 'Укажите путь к файлу'}), 400
        if len(path_str) > MAX_PATH_LEN or '\x00' in path_str:
            return jsonify({'success': False, 'error': 'Некорректный путь'}), 400
        try:
            resolved = _resolve(path_str)
            data = _load(resolved)
        except ValueError as e:
            return jsonify({'success': False, 'error': str(e)}), 400
        except Exception:
            return jsonify({'success': False, 'error': 'Некорректный путь'}), 400
        old = _path_setting()
        db.set_setting(SETTING_KEY, path_str)
        _audit(u, 'update', 'rating_path', {'old': old, 'new': path_str})
        return jsonify({'success': True, 'path': path_str, 'resolved_path': str(resolved),
                        'quarters': len(data['quarters']), 'banks': len(data['rows'])})

    @app.route('/api/plugins/rating/upload', methods=['POST'])
    def _rating_upload():
        u = _user()
        if not u:
            return jsonify({'success': False, 'error': 'auth'}), 401
        if u.get('role') != 'admin':
            return jsonify({'success': False, 'error': 'Загружать таблицу может только администратор'}), 403
        if request.content_length and request.content_length > MAX_UPLOAD + 256 * 1024:
            return jsonify({'success': False, 'error': 'Файл больше 10 МБ'}), 400
        f = request.files.get('file')
        if not f or not f.filename:
            return jsonify({'success': False, 'error': 'Файл не выбран'}), 400
        name = Path(f.filename.replace('\\', '/')).name[:255]
        if Path(name).suffix.lower() not in ALLOWED_EXT:
            return jsonify({'success': False, 'error': 'Нужен файл .xlsx'}), 400
        raw = f.stream.read(MAX_UPLOAD + 1)
        if len(raw) > MAX_UPLOAD:
            return jsonify({'success': False, 'error': 'Файл больше 10 МБ'}), 400
        try:
            data = _parse(raw)
        except ValueError as e:
            return jsonify({'success': False, 'error': str(e)}), 400
        dest = _resolve(UPLOAD_REL)
        tmp = dest.with_name('.rating_' + secrets.token_hex(6) + '.tmp')
        try:
            dest.parent.mkdir(parents=True, exist_ok=True)
            tmp.write_bytes(raw)
            os.replace(str(tmp), str(dest))
        except OSError as e:
            print('[rating] upload save: ' + str(e))
            try:
                tmp.unlink()
            except OSError:
                pass
            return jsonify({'success': False, 'error': 'Не удалось сохранить файл на сервере'}), 500
        old = _path_setting()
        db.set_setting(SETTING_KEY, UPLOAD_REL)
        with _LOCK:
            _CACHE['key'] = None
        _audit(u, 'upload', 'rating_file', {'old_path': old, 'new_path': UPLOAD_REL,
                                            'file': name, 'size': len(raw)})
        return jsonify({'success': True, 'path': UPLOAD_REL, 'resolved_path': str(dest), 'file': name,
                        'quarters': len(data['quarters']), 'banks': len(data['rows'])})

    def _audit(u, kind, entity, details):
        try:
            db.exec('INSERT INTO audit_log (ts, user_id, username, kind, entity, entity_id, details) VALUES (?,?,?,?,?,?,?)',
                    (datetime.now().strftime('%Y-%m-%d %H:%M:%S'), u.get('id'), u.get('username', ''),
                     kind, entity, SETTING_KEY, json.dumps(details, ensure_ascii=False)))
        except Exception as _e:
            print('[rating] audit: ' + str(_e))


_JS = r"""
(function(){
'use strict';
if (window.__trkRatingV1) return;
window.__trkRatingV1 = true;

var POLL_MS = 30000;
var st = { data: null, quarter: '', version: '', timer: null, busy: false, again: false, uploading: false };
var MAX_UPLOAD = 10 * 1024 * 1024;

function byId(id){ return document.getElementById(id); }
function esc(s){ return String(s == null ? '' : s).replace(/[&<>"']/g, function(c){
    return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
function fmt(v){ return v.toLocaleString('ru-RU', {minimumFractionDigits: 3, maximumFractionDigits: 3}); }
function fmt2(v){ return v.toLocaleString('ru-RU', {minimumFractionDigits: 2, maximumFractionDigits: 2}); }
function panel(){ return byId('panel-rating'); }
function isActive(){ var p = panel(); return !!(p && p.classList.contains('active')); }

(function injectCss(){
    if (byId('trkRatingCss')) return;
    var s = document.createElement('style');
    s.id = 'trkRatingCss';
    s.textContent = [
      '#panel-rating .rt-wrap{max-width:1500px;margin:0 auto;padding:4px 0 24px}',
      '#panel-rating .rt-cols{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px;align-items:stretch}',
      '@media (max-width:1100px){#panel-rating .rt-cols{grid-template-columns:1fr}}',
      '#panel-rating .rt-card-title{font-weight:700;color:var(--trk-text);margin-bottom:6px}',
      '#panel-rating .rt-head{display:flex;align-items:baseline;gap:14px;flex-wrap:wrap;margin-bottom:14px}',
      '#panel-rating .rt-title{font-size:1.25rem;font-weight:700;color:var(--trk-text)}',
      '#panel-rating .rt-meta{font-size:12px;color:var(--trk-meta)}',
      '#panel-rating .rt-card{background:var(--trk-card-bg);border:1px solid var(--trk-card-border);border-radius:var(--trk-radius,16px);padding:18px 22px}',
      '#panel-rating .rt-chart{display:grid;grid-template-columns:max-content 1fr;column-gap:12px;row-gap:6px;align-items:center}',
      '#panel-rating .rt-bank{font-weight:600;color:var(--trk-text);text-align:right;white-space:nowrap;font-size:13px}',
      '#panel-rating .rt-track{position:relative;height:24px;border-left:1px solid var(--trk-meta)}',
      '#panel-rating .rt-grid{position:absolute;top:-3px;bottom:-3px;width:0;border-left:1px dashed var(--trk-card-border)}',
      '#panel-rating .rt-bar{position:relative;height:100%;background:#2e9e4f;border-radius:0 4px 4px 0;min-width:24px}',
      '#panel-rating .rt-bar.rt-top{outline:2px solid #f5d76e;outline-offset:1px}',
      '#panel-rating .rt-rank{position:absolute;left:0;top:0;width:24px;height:24px;display:flex;align-items:center;justify-content:center;background:rgba(0,0,0,.32);color:#fff;font-size:12px;font-weight:700}',
      '#panel-rating .rt-val{position:absolute;top:50%;transform:translateY(-50%);font-size:12px;color:var(--trk-text);white-space:nowrap;padding-left:6px}',
      '#panel-rating .rt-axis{position:relative;height:20px;border-top:1px solid var(--trk-meta)}',
      '#panel-rating .rt-tick{position:absolute;top:2px;transform:translateX(-50%);font-size:11px;color:var(--trk-meta);white-space:nowrap}',
      '#panel-rating .rt-axis-label{grid-column:2;text-align:center;font-size:12px;color:var(--trk-meta)}',
      '#panel-rating .rt-ylabel{font-size:12px;color:var(--trk-meta);text-align:right}',
      '#panel-rating .rt-qrow{grid-column:2;display:flex;justify-content:center;align-items:center;gap:8px;margin-top:6px}',
      '#panel-rating .rt-qrow label{font-size:13px;color:var(--trk-meta)}',
      '#panel-rating .rt-qrow select,#panel-rating .rt-admin input{background:var(--trk-input-bg);color:var(--trk-text);border:1px solid var(--trk-input-border);border-radius:8px;padding:6px 10px;font-size:14px}',
      '#panel-rating .rt-empty{padding:28px;text-align:center;color:var(--trk-meta)}',
      '#panel-rating .rt-error{color:#e74c3c}',
      '#panel-rating .rt-admin{margin-top:16px;display:flex;gap:8px;align-items:center;flex-wrap:wrap}',
      '#panel-rating .rt-admin input{flex:1 1 360px;min-width:0}',
      '#panel-rating .rt-admin-hint{flex-basis:100%;font-size:12px;color:var(--trk-meta);overflow-wrap:anywhere}',
      '#panel-rating .rt-modal{position:fixed;inset:0;z-index:10000;background:rgba(0,0,0,.5);display:flex;align-items:center;justify-content:center;padding:16px}',
      '#panel-rating .rt-modal-box{background:var(--trk-modal-bg,var(--trk-card-bg));border:1px solid var(--trk-card-border);border-radius:var(--trk-radius,16px);padding:18px 20px;width:min(520px,100%);box-shadow:0 12px 40px rgba(0,0,0,.35);display:flex;flex-direction:column;gap:12px}',
      '#panel-rating .rt-modal-head{display:flex;justify-content:space-between;align-items:center;gap:12px}',
      '#panel-rating .rt-modal-title{font-weight:700;font-size:1.05rem;color:var(--trk-text)}',
      '#panel-rating .rt-modal-x{background:none;border:0;font-size:24px;line-height:1;color:var(--trk-meta);cursor:pointer;padding:0 4px}',
      '#panel-rating .rt-drop{display:flex;flex-direction:column;align-items:center;gap:8px;padding:30px 16px;border:2px dashed var(--trk-input-border);border-radius:12px;cursor:pointer;text-align:center;color:var(--trk-text);transition:border-color .15s,background .15s}',
      '#panel-rating .rt-drop:focus-visible{outline:2px solid #2e9e4f;outline-offset:2px}',
      '#panel-rating .rt-drop.over{border-color:#2e9e4f;background:rgba(46,158,79,.1)}',
      '#panel-rating .rt-drop.busy{opacity:.6;pointer-events:none}',
      '#panel-rating .rt-drop-icon{font-size:34px;line-height:1}',
      '#panel-rating .rt-drop-text{font-weight:600}',
      '#panel-rating .rt-upload-status{font-size:13px;color:var(--trk-meta);min-height:1.2em;word-break:break-word}',
      '#panel-rating .rt-upload-status.err{color:#e74c3c}',
      '#panel-rating .rl-chart{display:grid;grid-template-columns:auto max-content minmax(0,1fr);column-gap:6px}',
      '#panel-rating .rl-ylabel{writing-mode:vertical-rl;transform:rotate(180deg);text-align:center;font-size:12px;color:var(--trk-meta);align-self:end;height:300px}',
      '#panel-rating .rl-yticks{position:relative;min-width:22px;height:300px;margin-top:28px}',
      '#panel-rating .rl-ytick{position:absolute;right:0;transform:translateY(50%);font-size:11px;color:var(--trk-meta);white-space:nowrap}',
      '#panel-rating .rl-plot{position:relative;height:300px;margin-top:28px;border-left:1px solid var(--trk-meta);border-bottom:1px solid var(--trk-meta);display:flex;align-items:flex-end;justify-content:space-around;gap:6px;padding:0 6px}',
      '#panel-rating .rl-hgrid{position:absolute;left:0;right:0;height:0;border-top:1px dashed var(--trk-card-border)}',
      '#panel-rating .rl-col{position:relative;flex:1 1 0;max-width:64px;min-width:0;height:100%;display:flex;flex-direction:column;justify-content:flex-end}',
      '#panel-rating .rl-stack{position:relative;display:flex;flex-direction:column-reverse;border-radius:4px 4px 0 0}',
      '#panel-rating .rl-seg{flex:none;display:flex;align-items:center;justify-content:center;font-size:11px;overflow:hidden;white-space:nowrap}',
      '#panel-rating .rl-seg.lead{background:#2563eb;color:#fff}',
      '#panel-rating .rl-seg.member{background:#14b8a6;color:#062b27}',
      '#panel-rating .rl-stack > .rl-seg:last-child{border-radius:4px 4px 0 0}',
      '#panel-rating .rl-total{position:absolute;bottom:100%;left:50%;transform:translateX(-50%);margin-bottom:5px;font-size:13px;font-weight:800;color:var(--trk-card-bg);background:var(--trk-text);border-radius:6px;padding:1px 6px;white-space:nowrap}',
      '#panel-rating .rl-xlabels{grid-column:3;display:flex;justify-content:space-around;gap:6px;padding:4px 6px 0 7px}',
      '#panel-rating .rl-xlabels span{flex:1 1 0;max-width:64px;min-width:0;text-align:center;font-size:12px;font-weight:600;color:var(--trk-text);white-space:nowrap}',
      '#panel-rating .rl-xaxis-label{grid-column:3;text-align:center;font-size:12px;color:var(--trk-meta);margin-top:4px}',
      '#panel-rating .rl-legend{grid-column:3;display:flex;justify-content:center;gap:14px;flex-wrap:wrap;margin-top:8px;font-size:12px;color:var(--trk-text)}',
      '#panel-rating .rl-legend i{display:inline-block;width:12px;height:12px;border-radius:3px;margin-right:6px;vertical-align:-1px}'
    ].join('\n');
    document.head.appendChild(s);
})();

function niceStep(max){
    if (!(max > 0)) return 1;
    var raw = max / 5, p = Math.pow(10, Math.floor(Math.log10(raw))), n = raw / p;
    return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * p;
}

/* ---- «Таблица текущих проектов»: лист «Данные для расчета QlikSense», сортировка по любому столбцу ---- */
(function injectProjectsCss(){
    if (byId('trkRatingProjCss')) return;
    var s = document.createElement('style');
    s.id = 'trkRatingProjCss';
    s.textContent = [
      '#panel-rating .rp-card{margin-top:16px;min-width:0}',
      '#panel-rating .rp-head{display:flex;align-items:baseline;justify-content:space-between;gap:6px 14px;flex-wrap:wrap;margin-bottom:8px}',
      '#panel-rating .rp-head .rt-card-title{margin-bottom:0}',
      '#panel-rating .rp-scroll{overflow:auto;max-height:72vh;border:1px solid var(--trk-card-border);border-radius:10px;-webkit-overflow-scrolling:touch}',
      '#panel-rating .rp-table{border-collapse:separate;border-spacing:0;width:max-content;min-width:100%;font-size:13px;color:var(--trk-text)}',
      '#panel-rating .rp-table th,#panel-rating .rp-table td{border-bottom:1px solid var(--trk-card-border);border-right:1px solid var(--trk-card-border);padding:6px 8px;vertical-align:top;text-align:left}',
      '#panel-rating .rp-table th:last-child,#panel-rating .rp-table td:last-child{border-right:0}',
      '#panel-rating .rp-table tbody tr:last-child td{border-bottom:0}',
      '#panel-rating .rp-table thead th{position:sticky;top:0;z-index:1;background:var(--trk-card-bg);padding:0;vertical-align:bottom;box-shadow:inset 0 -1px 0 var(--trk-card-border)}',
      '#panel-rating .rp-sort{display:flex;align-items:flex-end;gap:4px;width:100%;min-height:100%;background:none;border:0;padding:8px;font:inherit;font-weight:700;color:var(--trk-text);text-align:left;cursor:pointer;line-height:1.25}',
      '#panel-rating .rp-sort:hover{background:var(--trk-hover-row)}',
      '#panel-rating .rp-sort:focus-visible{outline:2px solid var(--trk-accent);outline-offset:-2px}',
      '#panel-rating .rp-ind{flex:none;font-size:10px;color:var(--trk-meta);opacity:.55;margin-left:auto}',
      '#panel-rating th[aria-sort="ascending"] .rp-ind,#panel-rating th[aria-sort="descending"] .rp-ind{color:var(--trk-accent);opacity:1}',
      '#panel-rating .rp-table td{white-space:pre-wrap;overflow-wrap:anywhere}',
      '#panel-rating .rp-table .rp-num{text-align:center;white-space:nowrap}',
      '#panel-rating .rp-table th.rp-num .rp-sort{justify-content:center}',
      '#panel-rating .rp-table .rp-w1{min-width:44px}',
      '#panel-rating .rp-table .rp-w2{min-width:110px;max-width:180px}',
      '#panel-rating .rp-table .rp-w3{min-width:300px;max-width:440px}',
      '#panel-rating .rp-table tbody tr:hover td{background:var(--trk-hover-row)}',
      '#panel-rating .rp-table tr.rp-has-clip{cursor:pointer}',
      '#panel-rating .rp-clip{display:-webkit-box;-webkit-box-orient:vertical;-webkit-line-clamp:4;overflow:hidden}',
      '#panel-rating tr.rp-open .rp-clip{display:block;-webkit-line-clamp:unset;overflow:visible}',
      '#panel-rating tr.rp-has-clip:focus-visible{outline:2px solid var(--trk-accent);outline-offset:-2px}'
    ].join('\n');
    document.head.appendChild(s);
})();

var SEASONS = { 'зима': 0, 'весна': 1, 'лето': 2, 'осень': 3 };
var RE_DATE = /^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:\s+(\d{1,2}):(\d{2}))?$/;
var RE_SEASON = /^(зима|весна|лето|осень)\s+(\d{4})$/i;
var proj = { src: null, cols: [], kinds: [], width: [], rows: [], sort: { col: -1, dir: 0 }, open: {} };

function cellKind(v){
    if (v == null || v === '') return '';
    if (typeof v === 'number') return 'number';
    var s = String(v).trim();
    if (RE_DATE.test(s)) return 'date';
    if (RE_SEASON.test(s)) return 'season';
    return 'text';
}
function cellKey(v, kind){  // ключ для «своего» типа столбца, иначе null
    if (kind === 'number') return typeof v === 'number' ? v : null;
    var s = String(v).trim(), m;
    if (kind === 'date' && (m = s.match(RE_DATE))) return ((+m[3] * 100 + +m[2]) * 100 + +m[1]) * 10000 + (+m[4] || 0) * 100 + (+m[5] || 0);
    if (kind === 'season' && (m = s.match(RE_SEASON))) return +m[2] * 4 + SEASONS[m[1].toLowerCase()];
    return null;
}
function prepProjects(p){
    var cols = p.columns || [], rows = p.rows || [];
    proj.cols = cols;
    proj.kinds = cols.map(function(_, j){
        var cnt = { number: 0, date: 0, season: 0, text: 0 }, n = 0, maxLen = 0;
        rows.forEach(function(r){
            var k = cellKind(r[j]);
            if (!k) return;
            cnt[k]++; n++;
            maxLen = Math.max(maxLen, String(r[j]).length);
        });
        var best = ['number', 'date', 'season'].sort(function(a, b){ return cnt[b] - cnt[a]; })[0];
        proj.width[j] = maxLen > 120 ? 3 : (maxLen > 8 || String(cols[j]).length > 12) ? 2 : 1;
        return (n && cnt[best] * 2 >= n) ? best : 'text';
    });
    proj.rows = rows.map(function(r, i){
        return { i: i, cells: r, keys: r.map(function(v, j){
            if (v == null || v === '') return [2, 0, ''];
            var k = cellKey(v, proj.kinds[j]);
            return k == null ? [1, 0, String(v)] : [0, k, ''];
        }) };
    });
    proj.open = {};
}
function sortedRows(){
    var c = proj.sort.col, dir = proj.sort.dir;
    var list = proj.rows.slice();
    if (c < 0 || !dir) return list;
    list.sort(function(a, b){
        var x = a.keys[c], y = b.keys[c];
        if (x[0] !== y[0]) return x[0] - y[0];  // пустые ячейки всегда внизу
        var r = x[0] === 0 ? x[1] - y[1] : x[0] === 1 ? x[2].localeCompare(y[2], 'ru', { numeric: true, sensitivity: 'base' }) : 0;
        return (r * dir) || (a.i - b.i);
    });
    return list;
}
function fmtCell(v){
    if (v == null) return '';
    if (typeof v === 'number') return Number.isInteger(v) ? String(v) : v.toLocaleString('ru-RU', { maximumFractionDigits: 6 });
    return String(v);
}
function projBody(){
    return sortedRows().map(function(r){
        var clip = false;
        var tds = r.cells.map(function(v, j){
            var cls = 'rp-w' + proj.width[j] + (proj.kinds[j] === 'number' ? ' rp-num' : '');
            var t = fmtCell(v);
            if (proj.width[j] === 3 && (t.length > 160 || t.split('\n').length > 4)) { clip = true; return '<td class="' + cls + '"><div class="rp-clip">' + esc(t) + '</div></td>'; }
            return '<td class="' + cls + '">' + esc(t) + '</td>';
        }).join('');
        var cls = (clip ? 'rp-has-clip' : '') + (clip && proj.open[r.i] ? ' rp-open' : '');
        return '<tr data-i="' + r.i + '"' + (cls ? ' class="' + cls.trim() + '"' : '') +
            (clip ? ' tabindex="0" aria-expanded="' + (proj.open[r.i] ? 'true' : 'false') + '" title="Нажмите, чтобы ' + (proj.open[r.i] ? 'свернуть' : 'раскрыть') + ' текст"' : '') + '>' + tds + '</tr>';
    }).join('');
}
function projHead(){
    return '<tr>' + proj.cols.map(function(name, j){
        var on = proj.sort.col === j && proj.sort.dir;
        var aria = on ? (proj.sort.dir > 0 ? 'ascending' : 'descending') : 'none';
        var ind = on ? (proj.sort.dir > 0 ? '▲' : '▼') : '⇅';
        return '<th class="rp-w' + proj.width[j] + (proj.kinds[j] === 'number' ? ' rp-num' : '') + '" aria-sort="' + aria + '">' +
            '<button type="button" class="rp-sort" data-col="' + j + '" title="Сортировать: ' + esc(name) + '">' +
            '<span>' + esc(name) + '</span><span class="rp-ind" aria-hidden="true">' + ind + '</span></button></th>';
    }).join('') + '</tr>';
}
function renderProjects(){
    var box = byId('ratingProjects');
    if (!box) return;
    var d = st.data;
    if (!d) { box.innerHTML = '<div class="rt-empty">Загрузка…</div>'; return; }
    if (d.file_error) { box.innerHTML = '<div class="rt-empty rt-error">' + esc(d.file_error) + '</div>'; return; }
    var p = d.projects;
    if (!p) { box.innerHTML = '<div class="rt-empty">Нет данных о проектах</div>'; return; }
    if (p.error) { box.innerHTML = '<div class="rt-empty rt-error">' + esc(p.error) + '</div>'; return; }
    if (p !== proj.src) {
        var keep = proj.src && proj.src.columns && p.columns && proj.src.columns.join('\u0001') === p.columns.join('\u0001');
        proj.src = p;
        if (!keep) proj.sort = { col: -1, dir: 0 };
        prepProjects(p);
    }
    var rows = proj.rows.length, total = p.total || rows;
    var meta = 'Строк: ' + rows + (total > rows ? ' из ' + total + ' (показаны первые ' + rows + ')' : '') +
        ' · сортировка — нажмите на заголовок столбца';
    if (!proj.cols.length || !rows) {
        box.innerHTML = '<div class="rt-empty">На листе «Данные для расчета QlikSense» нет строк с данными</div>';
        return;
    }
    box.innerHTML = '<div class="rp-head"><div class="rt-meta" id="ratingProjectsMeta">' + esc(meta) + '</div></div>' +
        '<div class="rp-scroll" id="ratingProjectsScroll"><table class="rp-table"><thead>' + projHead() + '</thead><tbody>' + projBody() + '</tbody></table></div>';
}
function refreshProjects(){
    var sc = byId('ratingProjectsScroll');
    var top = sc ? sc.scrollTop : 0, left = sc ? sc.scrollLeft : 0;
    var t = sc && sc.querySelector('table');
    if (!t) { renderProjects(); return; }
    t.tHead.innerHTML = projHead();
    t.tBodies[0].innerHTML = projBody();
    sc.scrollTop = top; sc.scrollLeft = left;
}
function toggleProjRow(tr){
    var i = +tr.getAttribute('data-i');
    if (proj.open[i]) delete proj.open[i]; else proj.open[i] = true;
    tr.classList.toggle('rp-open', !!proj.open[i]);
    tr.setAttribute('aria-expanded', proj.open[i] ? 'true' : 'false');
    tr.title = 'Нажмите, чтобы ' + (proj.open[i] ? 'свернуть' : 'раскрыть') + ' текст';
}
document.addEventListener('click', function(e){
    if (!e.target || !e.target.closest) return;
    var b = e.target.closest('#ratingProjects .rp-sort');
    if (b) {
        var c = +b.getAttribute('data-col');
        // по возрастанию -> по убыванию -> исходный порядок листа
        if (proj.sort.col !== c) proj.sort = { col: c, dir: 1 };
        else proj.sort.dir = proj.sort.dir === 1 ? -1 : proj.sort.dir === -1 ? 0 : 1;
        if (!proj.sort.dir) proj.sort.col = -1;
        refreshProjects();
        var nb = document.querySelector('#ratingProjects .rp-sort[data-col="' + c + '"]');
        if (nb) nb.focus({ preventScroll: true });
        return;
    }
    var tr = e.target.closest('#ratingProjects tr.rp-has-clip');
    if (tr) {
        var sel = window.getSelection && window.getSelection();
        if (sel && String(sel).length) return;  // пользователь выделяет текст — не сворачиваем
        toggleProjRow(tr);
    }
});
document.addEventListener('keydown', function(e){
    if ((e.key === 'Enter' || e.key === ' ') && e.target && e.target.matches && e.target.matches('#ratingProjects tr.rp-has-clip')) {
        e.preventDefault();
        toggleProjRow(e.target);
    }
});

function renderChart(){
    var box = byId('ratingChart');
    if (!box) return;
    var d = st.data;
    if (!d) { box.innerHTML = '<div class="rt-empty">Загрузка…</div>'; return; }
    if (d.file_error) { box.innerHTML = '<div class="rt-empty rt-error">' + esc(d.file_error) + '</div>'; return; }
    var qs = d.quarters || [];
    if (!qs.length) { box.innerHTML = '<div class="rt-empty">В таблице нет кварталов</div>'; return; }
    if (qs.indexOf(st.quarter) < 0) st.quarter = qs[0];
    var qi = qs.indexOf(st.quarter);
    var rows = (d.rows || []).map(function(r){ return { bank: r.bank, v: r.values[qi] }; })
        .filter(function(r){ return typeof r.v === 'number' && isFinite(r.v); })
        .sort(function(a, b){ return b.v - a.v || a.bank.localeCompare(b.bank, 'ru'); });
    var prevKey = null, rank = 0;
    rows.forEach(function(r, i){  // место: одинаковые баллы (до 3 знаков) делят место
        var k = Math.round(r.v * 1000);
        if (k !== prevKey) { rank = i + 1; prevKey = k; }
        r.rank = rank;
    });
    var max = rows.length ? Math.max(0, rows[0].v) : 0;
    var step = niceStep(max), top = Math.max(step, Math.ceil(max / step) * step);
    var ticks = []; for (var t = 0; t <= top + step / 1e6; t += step) ticks.push(t);
    var grid = ticks.slice(1).map(function(t){ return '<div class="rt-grid" style="left:' + (t / top * 100) + '%"></div>'; }).join('');
    var html = '<div class="rt-chart">';
    html += '<div class="rt-ylabel">Банк</div><div></div>';
    if (!rows.length) html += '<div></div><div class="rt-empty">Нет баллов за выбранный квартал</div>';
    rows.forEach(function(r){
        var w = Math.max(0, r.v) / top * 100;
        html += '<div class="rt-bank">' + esc(r.bank) + '</div>' +
            '<div class="rt-track">' + grid + '<div class="rt-bar' + (r.rank <= 5 ? ' rt-top' : '') + '" style="width:' + w + '%" title="' + esc(r.rank + ' место · ' + r.bank + ': ' + fmt(r.v)) + '">' +
            '<span class="rt-rank">' + r.rank + '</span></div>' +
            '<span class="rt-val" style="left:max(24px, ' + w + '%)">' + fmt(r.v) + '</span></div>';
    });
    html += '<div></div><div class="rt-axis">' + ticks.map(function(t){
        return '<span class="rt-tick" style="left:' + (t / top * 100) + '%">' + esc(String(+t.toFixed(6)).replace('.', ',')) + '</span>';
    }).join('') + '</div>';
    html += '<div></div><div class="rt-axis-label">Количество баллов</div>';
    html += '<div></div><div class="rt-qrow"><label for="ratingQuarter">Квартал</label><select id="ratingQuarter">' +
        qs.map(function(q){ return '<option value="' + esc(q) + '"' + (q === st.quarter ? ' selected' : '') + '>' + esc(q) + '</option>'; }).join('') +
        '</select></div></div>';
    box.innerHTML = html;
}

function renderLoad(){
    var box = byId('ratingLoadChart');
    if (!box) return;
    var d = st.data;
    if (!d) { box.innerHTML = '<div class="rt-empty">Загрузка…</div>'; return; }
    if (d.file_error) { box.innerHTML = '<div class="rt-empty rt-error">' + esc(d.file_error) + '</div>'; return; }
    var L = d.load || {};
    if (L.error) { box.innerHTML = '<div class="rt-empty rt-error">' + esc(L.error) + '</div>'; return; }
    var rows = (L.rows || []).map(function(r){
        var lead = Number(r.lead) || 0, member = Number(r.member) || 0;
        return { bank: r.bank, lead: lead, member: member, total: lead + member };
    }).sort(function(a, b){ return b.total - a.total || a.bank.localeCompare(b.bank, 'ru'); });
    if (!rows.length) { box.innerHTML = '<div class="rt-empty">Нет данных о проектах</div>'; return; }
    var H = 300;
    var max = Math.max(0, rows[0].total);
    var step = niceStep(max), top = Math.max(step, Math.ceil(max / step) * step);
    var ticks = []; for (var t = 0; t <= top + step / 1e6; t += step) ticks.push(t);
    function seg(cls, v, total, label){
        if (!(v > 0)) return '';
        var px = v / top * H;
        return '<div class="rl-seg ' + cls + '" style="height:' + (v / total * 100) + '%" title="' + esc(label + ': ' + fmt2(v)) + '">' +
            (px >= 15 ? fmt2(v) : '') + '</div>';
    }
    var html = '<div class="rl-chart">';
    html += '<div class="rl-ylabel">Количество проектов</div>';
    html += '<div class="rl-yticks">' + ticks.map(function(t){
        return '<span class="rl-ytick" style="bottom:' + (t / top * 100) + '%">' + esc(String(+t.toFixed(6)).replace('.', ',')) + '</span>';
    }).join('') + '</div>';
    html += '<div class="rl-plot">' + ticks.slice(1).map(function(t){
        return '<div class="rl-hgrid" style="bottom:' + (t / top * 100) + '%"></div>';
    }).join('');
    rows.forEach(function(r){
        html += '<div class="rl-col"><div class="rl-stack" style="height:' + (Math.max(0, r.total) / top * 100) + '%">' +
            seg('lead', r.lead, r.total, 'Руководитель') + seg('member', r.member, r.total, 'Участник') +
            '<span class="rl-total" title="' + esc(r.bank + ': ' + fmt2(r.total)) + '">' + fmt2(r.total) + '</span></div></div>';
    });
    html += '</div>';
    html += '<div class="rl-xlabels">' + rows.map(function(r){ return '<span>' + esc(r.bank) + '</span>'; }).join('') + '</div>';
    html += '<div class="rl-xaxis-label">Банк</div>';
    html += '<div class="rl-legend"><span><i style="background:#2563eb"></i>В качестве руководителя</span>' +
        '<span><i style="background:#14b8a6"></i>В качестве участника</span></div>';
    html += '</div>';
    box.innerHTML = html;
}

function renderMeta(){
    var m = byId('ratingMeta');
    if (m) m.textContent = st.data && st.data.updated_at ? 'Файл обновлён: ' + st.data.updated_at : '';
    var a = byId('ratingAdmin');
    if (!a) return;
    var d = st.data;
    if (!d || !d.can_edit_path) { a.hidden = true; a.innerHTML = ''; return; }
    a.hidden = false;
    var inp = byId('ratingPathInput');
    if (!inp) {
        a.innerHTML = '<label for="ratingPathInput" class="rt-meta">Путь к файлу таблицы</label>' +
            '<input type="text" id="ratingPathInput" autocomplete="off" spellcheck="false">' +
            '<button type="button" class="btn btn-primary" id="ratingPathSave">Сохранить</button>' +
            '<button type="button" class="btn" id="ratingUploadOpen">📂 Загрузить файл…</button>' +
            '<div class="rt-admin-hint" id="ratingPathHint"></div>';
        inp = byId('ratingPathInput');
        inp.value = d.path || '';
    } else if (document.activeElement !== inp && !inp.dataset.dirty) {
        inp.value = d.path || '';
    }
    var h = byId('ratingPathHint');
    if (h) h.textContent = 'Листы «Рейтинг QlikSense», «Вовлечённость и загрузка ТБ.ПР» и «Данные для расчета QlikSense». Относительный путь считается от папки core. Сейчас читается: ' + (d.resolved_path || '—');
}

function load(force){
    if (st.busy) { if (force) st.again = true; return; }
    st.busy = true;
    var known = (!force && st.data && st.version && !st.data.file_error) ? st.version : '';
    fetch('/api/plugins/rating/data' + (known ? '?v=' + encodeURIComponent(known) : ''), { credentials: 'same-origin', cache: 'no-store' })
        .then(function(r){ return r.json(); })
        .then(function(d){
            if (!d || !d.success) throw new Error((d && d.error) || 'Ошибка загрузки');
            if (d.unchanged) {  // файл не менялся: обновляем только служебные поля
                if (st.data && d.version === st.version) {
                    ['can_edit_path', 'path', 'resolved_path', 'updated_at'].forEach(function(k){
                        if (k in d) st.data[k] = d[k]; else delete st.data[k];
                    });
                    renderMeta();
                } else st.again = true;
                return;
            }
            var changed = force || !st.data || d.version !== st.version || d.file_error !== st.data.file_error;
            st.data = d; st.version = d.version;
            if (changed) { renderChart(); renderLoad(); renderProjects(); }
            renderMeta();
        })
        .catch(function(e){
            if (!st.data) { st.data = { file_error: e.message || 'Ошибка загрузки', quarters: [], rows: [] }; renderChart(); renderLoad(); renderProjects(); }
        })
        .then(function(){ st.busy = false; if (st.again) { st.again = false; load(true); } });
}

/* ---- загрузка файла (admin): выбор с компьютера или перенос в окно ---- */
function uploadModal(){ return byId('ratingUploadModal'); }
function openUpload(){
    var p = panel();
    if (!p || uploadModal()) return;
    var ov = document.createElement('div');
    ov.id = 'ratingUploadModal';
    ov.className = 'rt-modal';
    ov.innerHTML = '<div class="rt-modal-box" role="dialog" aria-modal="true" aria-labelledby="ratingUploadTitle">' +
        '<div class="rt-modal-head"><div class="rt-modal-title" id="ratingUploadTitle">Загрузка таблицы рейтинга</div>' +
        '<button type="button" class="rt-modal-x" id="ratingUploadClose" aria-label="Закрыть">×</button></div>' +
        '<label class="rt-drop" id="ratingDrop" tabindex="0">' +
        '<input type="file" id="ratingFileInput" accept=".xlsx,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" hidden>' +
        '<span class="rt-drop-icon">📄</span><span class="rt-drop-text">Перетащите файл .xlsx сюда</span>' +
        '<span class="rt-meta">или</span><span class="btn btn-primary">Выбрать файл на компьютере</span></label>' +
        '<div class="rt-admin-hint">Нужен лист «Рейтинг QlikSense»; для графика проектов — лист «Вовлечённость и загрузка ТБ.ПР», для таблицы проектов — «Данные для расчета QlikSense». Размер до 10 МБ. Файл сохранится на сервере, и раздел будет показывать данные из него.</div>' +
        '<div class="rt-upload-status" id="ratingUploadStatus" aria-live="polite"></div></div>';
    p.appendChild(ov);
    var dz = byId('ratingDrop');
    if (dz) dz.focus();
}
function closeUpload(){
    if (st.uploading) return;
    var m = uploadModal();
    if (m && m.parentNode) m.parentNode.removeChild(m);
    var b = byId('ratingUploadOpen');
    if (b) b.focus();
}
function setUploadStatus(text, isErr){
    var s = byId('ratingUploadStatus');
    if (!s) return;
    s.textContent = text || '';
    s.classList.toggle('err', !!isErr);
}
function uploadFile(file){
    if (!file || st.uploading) return;
    if (!/\.(xlsx|xlsm)$/i.test(file.name || '')) { setUploadStatus('❌ Нужен файл .xlsx', true); return; }
    if (file.size > MAX_UPLOAD) { setUploadStatus('❌ Файл больше 10 МБ', true); return; }
    st.uploading = true;
    var dz = byId('ratingDrop');
    if (dz) dz.classList.add('busy');
    setUploadStatus('Загрузка «' + file.name + '»…', false);
    var fd = new FormData();
    fd.append('file', file, file.name);
    window.trkApiJson('/api/plugins/rating/upload', { method: 'POST', body: fd, label: 'Загрузка таблицы' })
        .then(function(r){
            if (!r.success) throw new Error(r.error || 'Ошибка');
            st.uploading = false;
            var inp = byId('ratingPathInput');
            if (inp) { delete inp.dataset.dirty; inp.value = r.path || ''; }
            if (window.trkNotify) window.trkNotify('✅ Файл «' + r.file + '» загружен: банков ' + r.banks + ', кварталов ' + r.quarters, 'success');
            closeUpload();
            load(true);
        })
        .catch(function(err){
            st.uploading = false;
            setUploadStatus('❌ ' + (err && err.message || err), true);
        })
        .then(function(){
            var d2 = byId('ratingDrop'); if (d2) d2.classList.remove('busy');
            var fi = byId('ratingFileInput'); if (fi) fi.value = '';
        });
}
function inDrop(t){ return !!(t && t.closest && t.closest('#ratingDrop')); }
function hasFiles(e){
    var dt = e.dataTransfer;
    if (!dt || !dt.types) return false;
    for (var i = 0; i < dt.types.length; i++) if (dt.types[i] === 'Files') return true;
    return false;
}
['dragenter', 'dragover'].forEach(function(type){
    document.addEventListener(type, function(e){
        if (!uploadModal() || !hasFiles(e)) return;
        e.preventDefault();  // иначе браузер откроет файл вместо загрузки
        var dz = byId('ratingDrop');
        if (dz) dz.classList.toggle('over', inDrop(e.target));
        if (e.dataTransfer) e.dataTransfer.dropEffect = inDrop(e.target) ? 'copy' : 'none';
    });
});
document.addEventListener('dragleave', function(e){
    var dz = byId('ratingDrop');
    if (dz && inDrop(e.target) && !inDrop(e.relatedTarget)) dz.classList.remove('over');
});
document.addEventListener('drop', function(e){
    if (!uploadModal() || !hasFiles(e)) return;
    e.preventDefault();
    var dz = byId('ratingDrop');
    if (dz) dz.classList.remove('over');
    if (!inDrop(e.target)) return;
    var files = e.dataTransfer.files;
    if (files.length > 1) { setUploadStatus('❌ Перетащите один файл', true); return; }
    uploadFile(files[0]);
});
document.addEventListener('keydown', function(e){
    if (!uploadModal()) return;
    if (e.key === 'Escape') { e.preventDefault(); closeUpload(); return; }
    if ((e.key === 'Enter' || e.key === ' ') && e.target && e.target.id === 'ratingDrop') {
        e.preventDefault();
        var fi = byId('ratingFileInput'); if (fi && !st.uploading) fi.click();
    }
});

function startPolling(){
    stopPolling();
    st.timer = setInterval(function(){
        if (!isActive()) { stopPolling(); return; }
        if (document.visibilityState === 'visible') load(false);
    }, POLL_MS);
}
function stopPolling(){ if (st.timer) { clearInterval(st.timer); st.timer = null; } }
function activate(){ load(true); startPolling(); }
window.__trkRatingRender = { activate: activate };

document.addEventListener('click', function(e){
    if (!e.target || !e.target.closest) return;
    if (e.target.closest('.tracker-tab[data-tab="rating"]')) { setTimeout(activate, 0); return; }
    if (e.target.closest('.tracker-tab[data-tab]') && !e.target.closest('.tracker-tab[data-tab="stats"]')) stopPolling();
    if (e.target.closest('#ratingUploadOpen')) { openUpload(); return; }
    if (e.target.closest('#ratingUploadClose') || (e.target.id === 'ratingUploadModal')) { closeUpload(); return; }
    if (e.target.closest('#ratingPathSave')) {
        var inp = byId('ratingPathInput');
        var path = inp ? inp.value.trim() : '';
        if (!path) { if (window.trkNotify) window.trkNotify('❌ Укажите путь к файлу', 'error'); return; }
        window.trkApiJson('/api/plugins/rating/path', {
            method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({ path: path })
        }).then(function(r){
            if (!r.success) throw new Error(r.error || 'Ошибка');
            if (inp) delete inp.dataset.dirty;
            if (window.trkNotify) window.trkNotify('✅ Путь сохранён: банков ' + r.banks + ', кварталов ' + r.quarters, 'success');
            load(true);
        }).catch(function(err){ if (window.trkNotify) window.trkNotify('❌ ' + (err.message || err), 'error'); });
    }
});
document.addEventListener('input', function(e){ if (e.target && e.target.id === 'ratingPathInput') e.target.dataset.dirty = '1'; });
document.addEventListener('change', function(e){
    if (e.target && e.target.id === 'ratingQuarter') { st.quarter = e.target.value; renderChart(); }
    if (e.target && e.target.id === 'ratingFileInput' && e.target.files && e.target.files[0]) uploadFile(e.target.files[0]);
});
document.addEventListener('visibilitychange', function(){ if (document.visibilityState === 'visible' && isActive()) load(false); });

function boot(){ if (isActive()) activate(); }
if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot); else boot();
})();
"""
