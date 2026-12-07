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
(даты -> «дд.мм.гггг»), кроме столбцов «Номер» и «Дата обновления». Лист тоже
необязателен. Сортировка, фильтры, порядок/скрытие столбцов и масштаб — на клиенте.
Путь к файлу хранится в settings (ключ rating.xlsx_path), меняет его только
администратор. Относительный путь считается от каталога core/.
Файл перечитывается при изменении mtime/size, а также по кнопке «Обновить»
(/data?refresh=1, мимо кеша); frontend опрашивает API, пока вкладка открыта. Разметка вкладки — в tracker.html.
Режим редактирования таблицы проектов (кнопка-карандаш, только admin): POST /cells пишет
правки прямо в XLSX (openpyxl, атомарная замена файла, копия прежней версии — *.before_edit.xlsx),
после чего клиент перерисовывает оба графика и таблицу из перечитанного файла.
"""
__version__ = '1.4'
__description__ = 'Рейтинг и загрузка ТБ: баллы банков по кварталам, количество и таблица текущих проектов из XLSX'

import io
import json
import math
import os
import posixpath
import re
import secrets
import threading
import time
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
PROJECTS_SKIP_COLS = ('номер', 'дата обновления')  # столбцы листа проектов, которые не показываются
ORDER_COL = '№'                          # добавляется первым: номер строки данных на листе (1 — первая под заголовками)
EDIT_MAX_CELLS = 500                   # правок за один запрос /cells
EDIT_MAX_LEN = 32000                   # символов в одной ячейке (лимит Excel — 32767)
RE_EDIT_NUM = re.compile(r'^[+-]?\d+(?:[.,]\d+)?$')
RE_EDIT_DATE = re.compile(r'^(\d{1,2})\.(\d{1,2})\.(\d{4})$')
FORCE_MIN_GAP = 2.0                    # кнопка «Обновить»: не чаще одного перечитывания файла за 2 с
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
    есть заголовок или хотя бы одно значение; полностью пустые строки пропускаются.
    Столбцы из PROJECTS_SKIP_COLS («Номер», «Дата обновления») не отдаются; первым идёт
    ORDER_COL — исходный порядковый номер строки на листе (если такого столбца на листе нет)."""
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
    keep = [k for k, n in enumerate(names) if _norm(n) not in PROJECTS_SKIP_COLS]
    used, names = [used[k] for k in keep], [names[k] for k in keep]
    date_cols = [_norm(n).startswith('дата') for n in names]
    add_no = _norm(ORDER_COL) not in [_norm(n) for n in names]
    out, ks = [], []
    for k, r in enumerate(body, 1):  # k — исходный порядковый номер строки на листе
        cells = [_cell(r[j] if j < len(r) else None, dc) for j, dc in zip(used, date_cols)]
        if any(c is not None for c in cells):
            out.append(([k] if add_no else []) + cells)
            ks.append(k)
    # для режима редактирования: строка листа = header_row + k, столбец листа — src_cols (с 1; None — не правится)
    return {'columns': ([ORDER_COL] if add_no else []) + names, 'rows': out[:MAX_PROJECT_ROWS],
            'keys': ks[:MAX_PROJECT_ROWS], 'header_row': hdr_i + 1,
            'src_cols': ([None] if add_no else []) + [j + 1 for j in used],
            'total': len(out), 'error': ''}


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


def _load(resolved, force=False):
    """Читает файл с кешем по (путь, mtime, size). Бросает ValueError с текстом для UI.
    force=True (кнопка «Обновить») перечитывает файл мимо кеша, но не чаще FORCE_MIN_GAP."""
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
            if not force or time.monotonic() - _CACHE.get('forced_at', 0.0) < FORCE_MIN_GAP:
                return _CACHE['data']
        if force:
            _CACHE['forced_at'] = time.monotonic()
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


class EditConflict(ValueError):
    pass


_SAVE_LOCK = threading.Lock()


def _edit_value(raw, old, date_col):
    """Текст из редактора -> значение ячейки. Пусто -> None; число -> число (если в ячейке не текст);
    в столбце «Дата…» «дд.мм.гггг» -> дата; иначе текст как введён (без пробелов по краям)."""
    t = str('' if raw is None else raw).replace('\r\n', '\n').replace('\r', '\n').strip()
    if not t:
        return None
    if date_col:
        m = RE_EDIT_DATE.match(t)
        if m:
            try:
                return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            except ValueError:
                pass
    if RE_EDIT_NUM.match(t) and not isinstance(old, str):
        v = float(t.replace(',', '.'))
        return int(v) if (v.is_integer() and '.' not in t and ',' not in t) else v
    return t


_RE_CELL_REF = re.compile(r'^([A-Z]+)(\d+)$')


def _col_letters(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _col_index(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def _xml_text(t):
    t = t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    return ''.join(ch for ch in t if ch in '\t\n' or ord(ch) >= 32)  # управляющие символы XML не допускает


def _patch_xlsx(raw, sheet_title, patches):
    """Меняет ячейки одного листа прямо в XML внутри XLSX; остальные части книги (формулы с их
    значениями, стили, рисунки, диаграммы, другие листы) копируются байт в байт.
    patches: {(row, col): value} — value: None / str / int / float / datetime."""
    zin = zipfile.ZipFile(io.BytesIO(raw))
    names = zin.namelist()
    ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
          'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
          'p': 'http://schemas.openxmlformats.org/package/2006/relationships'}
    wbx = zin.read('xl/workbook.xml')
    rid = None
    for sh in ET.fromstring(wbx).iter('{%s}sheet' % ns['m']):
        if sh.get('name') == sheet_title:
            rid = sh.get('{%s}id' % ns['r'])
    target = None
    for rel in ET.fromstring(zin.read('xl/_rels/workbook.xml.rels')).iter('{%s}Relationship' % ns['p']):
        if rel.get('Id') == rid:
            target = rel.get('Target')
    if not target:
        raise ValueError('Не найден лист «%s» в файле' % sheet_title)
    part = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl', target))
    if part not in names:
        raise ValueError('Не найден лист «%s» в файле' % sheet_title)
    xml = zin.read(part).decode('utf-8')
    if '<row' not in xml or '<c ' not in xml:
        raise ValueError('Формат листа не поддерживается для правки из трекера — правьте файл в Excel')
    wb_text = wbx.decode('utf-8')
    base = datetime(1904, 1, 1) if re.search(r'date1904="(1|true)"', wb_text) else datetime(1899, 12, 30)

    def date_style(col):  # стиль даты: берём у соседней ячейки этого столбца
        for m in re.finditer(r'<c\b[^>]*\br="' + _col_letters(col) + r'\d+"[^>]*\bs="(\d+)"', xml):
            return m.group(1)
        return None

    def cell_xml(ref, style, v):
        sa = ' s="%s"' % style if style else ''
        if v is None or v == '':
            return '<c r="%s"%s/>' % (ref, sa)
        if isinstance(v, datetime):
            d = v - base
            return '<c r="%s"%s><v>%s</v></c>' % (ref, sa, repr(d.days + d.seconds / 86400.0).rstrip('0').rstrip('.'))
        if isinstance(v, bool):
            return '<c r="%s"%s t="b"><v>%d</v></c>' % (ref, sa, int(v))
        if isinstance(v, (int, float)):
            return '<c r="%s"%s><v>%s</v></c>' % (ref, sa, repr(v))
        return '<c r="%s"%s t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (ref, sa, _xml_text(str(v)))

    for (row, col), v in sorted(patches.items()):
        ref = _col_letters(col) + str(row)
        rm = re.search(r'<row\b[^>]*\br="%d"[^>]*?(?:/>|>(.*?)</row>)' % row, xml, re.S)
        if not rm:
            raise ValueError('Строка %d не найдена на листе — правьте файл в Excel' % row)
        body = rm.group(1) or ''
        cm = re.search(r'<c\b[^>]*\br="%s"[^>]*?(?:/>|>.*?</c>)' % ref, body, re.S)
        style = None
        if cm:
            sm = re.search(r'\bs="(\d+)"', cm.group(0)[:cm.group(0).find('>') + 1])
            style = sm.group(1) if sm else None
        if isinstance(v, datetime) and not style:
            style = date_style(col)
        new_c = cell_xml(ref, style, v)
        if cm:
            body = body[:cm.start()] + new_c + body[cm.end():]
        else:  # ячейки не было: вставляем по порядку столбцов
            pos = len(body)
            for m in re.finditer(r'<c\b[^>]*\br="([A-Z]+)\d+"', body):
                if _col_index(m.group(1)) > col:
                    pos = m.start()
                    break
            body = body[:pos] + new_c + body[pos:]
        head = rm.group(0)
        head = head[:head.find('>') + 1]
        if head.endswith('/>'):
            head = head[:-2] + '>'
        xml = xml[:rm.start()] + head + body + '</row>' + xml[rm.end():]
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w') as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == part:
                data = xml.encode('utf-8')
            elif info.filename == 'xl/workbook.xml' and '<calcPr' in wb_text and 'fullCalcOnLoad' not in wb_text:
                data = wb_text.replace('<calcPr', '<calcPr fullCalcOnLoad="1"', 1).encode('utf-8')  # Excel пересчитает формулы
            zout.writestr(info, data)
    return out.getvalue()


def _save_cells(resolved, version, edits):
    """Пишет правки в лист проектов XLSX. edits: [{'k', 'j', 'name', 'value'}] —
    k = порядковый номер строки, j = индекс столбца в ответе /data, name — его заголовок.
    Возвращает число изменённых ячеек. ValueError — понятная причина для UI."""
    import openpyxl
    from openpyxl.cell.cell import MergedCell
    if resolved.suffix.lower() not in ALLOWED_EXT:
        raise ValueError('Нужен файл .xlsx')
    with _SAVE_LOCK:
        try:
            st = resolved.stat()
            raw = resolved.read_bytes()
        except OSError:
            raise ValueError('Не удалось прочитать файл таблицы')
        if version != '%d-%d' % (st.st_mtime_ns, st.st_size):
            raise EditConflict('Файл таблицы изменился после загрузки. Данные обновлены — повторите правку')
        # openpyxl здесь только читает: что и где менять. Пишем точечно в XML листа (_patch_xlsx),
        # иначе openpyxl при сохранении теряет значения формул, рисунки и диаграммы книги
        wb = openpyxl.load_workbook(io.BytesIO(raw))
        ws = next((wb[sn] for sn in wb.sheetnames if _norm(sn) == _norm(PROJECTS_SHEET)), None)
        if ws is None:
            raise ValueError('В файле нет листа «' + PROJECTS_SHEET + '»')
        info = _rows_to_projects(list(ws.iter_rows(min_row=1, values_only=True)))
        cols, src, hdr = info['columns'], info['src_cols'], info['header_row']
        body_len = ws.max_row - hdr
        patches = {}
        for e in edits:
            try:
                k, j = int(e.get('k')), int(e.get('j'))
            except (TypeError, ValueError, AttributeError):
                raise ValueError('Некорректная правка')
            if not (0 <= j < len(cols)) or cols[j] != e.get('name'):
                raise EditConflict('Столбцы на листе изменились. Данные обновлены — повторите правку')
            if src[j] is None:
                raise ValueError('Столбец «' + cols[j] + '» не редактируется')
            if not (1 <= k <= body_len):
                raise EditConflict('Строки на листе изменились. Данные обновлены — повторите правку')
            val = e.get('value')
            if val is not None and not isinstance(val, (str, int, float)):
                raise ValueError('Некорректное значение')
            if isinstance(val, str) and len(val) > EDIT_MAX_LEN:
                raise ValueError('Текст в ячейке длиннее %d символов' % EDIT_MAX_LEN)
            cell = ws.cell(row=hdr + k, column=src[j])
            if isinstance(cell, MergedCell):
                raise ValueError('Ячейка %s входит в объединённую область' % cell.coordinate)
            if cell.data_type == 'f':
                raise ValueError('В ячейке %s формула — её нужно править в Excel' % cell.coordinate)
            new = _edit_value(val, cell.value, _norm(cols[j]).startswith('дата'))
            if new == cell.value:
                continue
            patches[(cell.row, cell.column)] = new
        if not patches:
            return 0
        changed = len(patches)
        new_raw = _patch_xlsx(raw, ws.title, patches)
        _parse(new_raw)  # книга после правки должна читаться так же, как исходная
        backup = resolved.with_name(resolved.stem + '.before_edit' + resolved.suffix)
        tmp = resolved.with_name('.rating_' + secrets.token_hex(6) + '.tmp')
        try:
            backup.write_bytes(raw)
            tmp.write_bytes(new_raw)
            os.replace(str(tmp), str(resolved))
        except OSError as ex:
            print('[rating] save cells: ' + str(ex))
            try:
                tmp.unlink()
            except OSError:
                pass
            raise ValueError('Не удалось записать файл таблицы (возможно, он открыт в Excel)')
        with _LOCK:
            _CACHE['key'] = None
        return changed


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
            refresh = request.args.get('refresh') == '1'
            data = _load(_resolve(path_str), force=refresh)
            if not refresh and request.args.get('v') and request.args.get('v') == data['version']:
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

    @app.route('/api/plugins/rating/cells', methods=['POST'])
    def _rating_cells():
        u = _user()
        if not u:
            return jsonify({'success': False, 'error': 'auth'}), 401
        if u.get('role') != 'admin':
            return jsonify({'success': False, 'error': 'Править таблицу может только администратор'}), 403
        body = request.get_json(silent=True) or {}
        edits, version = body.get('edits'), str(body.get('version') or '')
        if not isinstance(edits, list) or not edits or not all(isinstance(e, dict) for e in edits):
            return jsonify({'success': False, 'error': 'Нет правок'}), 400
        if len(edits) > EDIT_MAX_CELLS:
            return jsonify({'success': False, 'error': 'Слишком много правок за раз (больше %d)' % EDIT_MAX_CELLS}), 400
        path_str = _path_setting()
        try:
            resolved = _resolve(path_str)
            changed = _save_cells(resolved, version, edits)
            data = _load(resolved)
        except EditConflict as e:
            return jsonify({'success': False, 'error': str(e), 'conflict': True}), 409
        except ValueError as e:
            return jsonify({'success': False, 'error': str(e)}), 400
        except Exception as e:
            print('[rating] cells: %s: %s' % (type(e).__name__, e))
            return jsonify({'success': False, 'error': 'Не удалось сохранить правки'}), 500
        if changed:
            _audit(u, 'update', 'rating_cells', {'path': path_str, 'cells': changed,
                                                  'edits': [{'k': e.get('k'), 'col': e.get('name')} for e in edits[:50]]})
        return jsonify({'success': True, 'saved': changed, 'can_edit_path': True, 'path': path_str,
                        'resolved_path': str(resolved), 'quarters': data['quarters'], 'rows': data['rows'],
                        'load': data.get('load'), 'projects': data.get('projects'),
                        'version': data['version'], 'updated_at': data['updated_at']})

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
var st = { data: null, quarter: '', sel: '', earlierQ: '', model: null, qsKey: '', qdrag: null, version: '', timer: null, busy: false, again: false, uploading: false, refreshing: false };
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
      '#panel-rating .rt-head{display:flex;align-items:center;gap:8px 14px;flex-wrap:wrap;margin-bottom:14px}',
      '#panel-rating .rt-tools{display:flex;align-items:center;gap:6px;margin-left:auto}',
      '#panel-rating .rt-ibtn{display:inline-flex;align-items:center;justify-content:center;flex:none;width:32px;height:32px;padding:0;box-sizing:border-box;border:1px solid var(--trk-input-border);border-radius:8px;background:var(--trk-input-bg);color:var(--trk-text);cursor:pointer}',
      '#panel-rating .rt-ibtn[hidden]{display:none}',
      '#panel-rating .rt-ibtn:hover{background:var(--trk-hover-row)}',
      '#panel-rating .rt-ibtn:focus-visible{outline:2px solid var(--trk-accent);outline-offset:1px}',
      '#panel-rating .rt-ibtn[disabled]{opacity:.55;cursor:default}',
      '#panel-rating .rt-ibtn.busy svg{animation:rtSpin .8s linear infinite}',
      '@keyframes rtSpin{to{transform:rotate(360deg)}}',
      '@media (prefers-reduced-motion:reduce){#panel-rating .rt-ibtn.busy svg{animation:none}}',
      '#panel-rating .rt-tbtn{display:inline-flex;align-items:center;gap:6px;height:30px;box-sizing:border-box;padding:0 12px;border:1px solid var(--trk-input-border);border-radius:8px;background:var(--trk-input-bg);color:var(--trk-text);font:inherit;font-size:12px;font-weight:600;cursor:pointer;white-space:nowrap}',
      '#panel-rating .rt-tbtn:hover{background:var(--trk-hover-row)}',
      '#panel-rating .rt-tbtn:focus-visible{outline:2px solid var(--trk-accent);outline-offset:1px}',
      '#panel-rating .rt-tbtn[disabled]{opacity:.55;cursor:default}',
      '#panel-rating .rt-tbtn.rt-primary{border-color:var(--trk-accent);color:var(--trk-accent)}',
      '#panel-rating .rt-qchart{display:flex;gap:16px;align-items:stretch}',
      '#panel-rating .rt-bars{flex:1 1 auto;min-width:0}',
      '#panel-rating .rq-wrap{position:relative;flex:none;width:104px;display:flex;flex-direction:column;padding-bottom:40px}',
      '#panel-rating .rq-title{font-size:12px;font-weight:700;color:var(--trk-meta);text-align:right;margin-bottom:4px}',
      '#panel-rating .rq{position:relative;flex:1 1 auto;cursor:pointer;touch-action:none;outline:none;border-radius:10px}',
      '#panel-rating .rq:focus-visible{box-shadow:0 0 0 2px var(--trk-accent)}',
      '#panel-rating .rq-area{position:absolute;left:0;right:0;top:12px;bottom:12px}',
      '#panel-rating .rq-rail{position:absolute;right:10px;top:0;bottom:0;width:2px;background:var(--trk-card-border);border-radius:2px}',
      '#panel-rating .rq-stop{position:absolute;left:0;right:0;display:flex;align-items:center;justify-content:flex-end;gap:8px;transform:translateY(-50%);pointer-events:none}',
      '#panel-rating .rq-lab{font-size:12px;color:var(--trk-meta);white-space:nowrap}',
      '#panel-rating .rq-stop i{flex:none;width:8px;height:8px;margin-right:7px;border-radius:50%;background:var(--trk-meta);opacity:.6}',
      '#panel-rating .rq-stop.on .rq-lab{color:var(--trk-text);font-weight:700}',
      '#panel-rating .rq-thumb{position:absolute;right:3px;width:16px;height:16px;box-sizing:border-box;border-radius:50%;background:#2e9e4f;border:2px solid var(--trk-card-bg);box-shadow:0 0 0 1px #2e9e4f;transform:translateY(-50%);transition:top .15s;pointer-events:none}',
      '#panel-rating .rq-stop.rq-edge i{width:14px;height:8px;margin-right:4px;border-radius:3px}',
      '#panel-rating .rq-thumb.rq-edge{right:0;width:22px;height:14px;border-radius:5px}',
      '#panel-rating .rq-earlier{position:absolute;left:0;right:0;bottom:6px}',
      '#panel-rating .rq-earlier[hidden]{display:none}',
      '#panel-rating .rq-select{width:100%;height:28px;box-sizing:border-box;padding:0 4px;border:1px solid var(--trk-input-border);border-radius:8px;background:var(--trk-input-bg);color:var(--trk-text);font:inherit;font-size:12px;cursor:pointer}',
      '#panel-rating .rq-select:focus-visible{outline:2px solid var(--trk-accent);outline-offset:1px}',
      '#panel-rating .rt-cap{font-size:12px;color:var(--trk-meta);margin-bottom:8px}',
      '#panel-rating .rt-rank.rt-rank-w{width:auto;min-width:24px;padding:0 4px;box-sizing:border-box}',
      '#panel-rating .rp-collapse{display:inline-flex;align-items:center;gap:8px;margin:-4px 0 -4px -6px;padding:4px 8px 4px 6px;border:0;border-radius:8px;background:none;color:inherit;font:inherit;text-align:left;cursor:pointer}',
      '#panel-rating .rp-collapse:hover{background:var(--trk-hover-row)}',
      '#panel-rating .rp-collapse:focus-visible{outline:2px solid var(--trk-accent);outline-offset:1px}',
      '#panel-rating .rp-chev{flex:none;width:7px;height:7px;margin:0 3px 3px;border-right:2px solid var(--trk-meta);border-bottom:2px solid var(--trk-meta);transform:rotate(45deg);transition:transform .15s}',
      '#panel-rating .rp-card.rp-collapsed .rp-chev{transform:rotate(-45deg);margin-bottom:0}',
      '#panel-rating .rp-sum{font-size:12px;font-weight:400;color:var(--trk-meta)}',
      '#panel-rating .rp-card.rp-collapsed #ratingProjects,#panel-rating .rp-card.rp-collapsed .rp-tools{display:none}',
      '#panel-rating .rp-card.rp-collapsed .rp-top{margin-bottom:0}',
      '@media (max-width:520px){#panel-rating .rq-wrap{width:84px}#panel-rating .rq-lab{font-size:11px}#panel-rating .rt-qchart{gap:10px}}',
      '#panel-rating .rt-title{font-size:1.25rem;font-weight:700;color:var(--trk-text)}',
      '#panel-rating .rt-meta{font-size:12px;color:var(--trk-meta)}',
      '#panel-rating .rt-card{background:var(--trk-card-bg);border:1px solid var(--trk-card-border);border-radius:var(--trk-radius,16px);padding:18px 22px}',
      '#panel-rating .rt-chart{display:grid;grid-template-columns:max-content 1fr;column-gap:12px;row-gap:6px;align-items:center;padding-right:14px}',
      '#panel-rating .rt-bank{font-weight:600;color:var(--trk-text);text-align:right;white-space:nowrap;font-size:13px}',
      '#panel-rating .rt-track{position:relative;height:24px;border-left:1px solid var(--trk-meta)}',
      '#panel-rating .rt-grid{position:absolute;top:-3px;bottom:-3px;width:0;border-left:1px dashed var(--trk-card-border)}',
      '#panel-rating .rt-bar{position:relative;height:100%;background:#2e9e4f;border-radius:0 4px 4px 0;min-width:24px}',
      '#panel-rating .rt-bar.rt-top{outline:2px solid #f5d76e;outline-offset:1px}',
      '#panel-rating .rt-bank .rt-rank-in{position:static;display:inline-flex;vertical-align:middle;margin-left:8px;border-radius:4px;background:var(--trk-meta);color:var(--trk-card-bg)}',
      '#panel-rating .rt-bank .rt-rank-in.rt-rank-w{width:34px}',
      '#panel-rating .rt-bank .rt-rank-in.rt-rank-top{background:#f5d76e;color:#1b1b1b}',
      '#panel-rating .ry-bar{display:flex;background:none;overflow:hidden;min-width:0}',
      '#panel-rating .ry-seg{min-width:28px;display:flex;align-items:center;justify-content:center;font-size:12px;font-weight:600;overflow:hidden;white-space:nowrap;box-shadow:inset -1px 0 0 rgba(0,0,0,.18)}',
      '#panel-rating .ry-seg:last-child{box-shadow:none}',
      '#panel-rating .ry-q0{background:#9ad5ae;color:#0c2a16}',
      '#panel-rating .ry-q1{background:#5dbb7c;color:#0c2a16}',
      '#panel-rating .ry-q2{background:#2e9e4f;color:#fff}',
      '#panel-rating .ry-q3{background:#1d6b35;color:#fff}',
      '#panel-rating .ry-sum{position:absolute;top:50%;transform:translateY(-50%);font-size:12px;font-weight:700;color:var(--trk-text);white-space:nowrap;padding-left:6px}',
      '#panel-rating .rt-chart .ry-legend{grid-column:2}',
      '#panel-rating .rp-table .rp-w0{width:1%;min-width:0;max-width:none}',
      '#panel-rating .rp-table th.rp-num .rp-hbtn,#panel-rating .rp-table th.rp-num .rp-hbtn *{white-space:normal;word-break:keep-all;overflow-wrap:normal;text-overflow:clip}',
      '#panel-rating .rp-table th.rp-w0 .rp-hbtn{white-space:normal;line-height:1.15;word-break:normal}',
      '#panel-rating .rp-znum{display:inline-flex;align-items:center;gap:2px;color:var(--trk-text)}',
      '#panel-rating .rp-znum input{width:52px;height:28px;padding:0 6px;border:1px solid var(--trk-input-border);border-radius:8px;background:var(--trk-input-bg,transparent);color:var(--trk-text);font:inherit;font-size:12px;text-align:right}',
      '#panel-rating #rpEdit.on{background:#b5eb7b;color:#1b1b1b;border-color:#b5eb7b}',
      '#panel-rating .rp-editing .rp-table td.rp-editable{cursor:text;box-shadow:inset 0 0 0 1px var(--trk-card-border)}',
      '#panel-rating .rp-editing .rp-table td.rp-editable:hover{box-shadow:inset 0 0 0 1px #2e9e4f}',
      '#panel-rating .rp-table td.rp-dirty{background:rgba(245,215,110,.22)}',
      '#panel-rating .rp-table td.rp-editing-cell{padding:2px}',
      '#panel-rating .rp-ed{display:block;width:100%;min-width:6em;box-sizing:border-box;resize:vertical;font:inherit;color:var(--trk-text);background:var(--trk-input-bg,var(--trk-card-bg));border:1px solid #2e9e4f;border-radius:6px;padding:4px 6px}',
      '#panel-rating .rt-rank{position:absolute;left:0;top:0;width:24px;height:24px;display:flex;align-items:center;justify-content:center;background:rgba(0,0,0,.32);color:#fff;font-size:12px;font-weight:700}',
      '#panel-rating .rt-val{position:absolute;top:50%;transform:translateY(-50%);font-size:12px;color:var(--trk-text);white-space:nowrap;padding-left:6px}',
      '#panel-rating .rt-axis{position:relative;height:20px;border-top:1px solid var(--trk-meta)}',
      '#panel-rating .rt-tick{position:absolute;top:2px;transform:translateX(-50%);font-size:11px;color:var(--trk-meta);white-space:nowrap}',
      '#panel-rating .rt-axis-label{grid-column:2;text-align:center;font-size:12px;color:var(--trk-meta)}',
      '#panel-rating .rt-ylabel{font-size:12px;color:var(--trk-meta);text-align:right}',
      '#panel-rating .rt-empty{padding:28px;text-align:center;color:var(--trk-meta)}',
      '#panel-rating .rt-error{color:#e74c3c}',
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
      '#panel-rating .rp-top{display:flex;align-items:center;justify-content:space-between;gap:8px 14px;flex-wrap:wrap;margin-bottom:8px}',
      '#panel-rating .rp-top .rt-card-title{margin-bottom:0}',
      '#panel-rating .rp-tools{display:flex;align-items:center;gap:10px 14px;flex-wrap:wrap;margin-left:auto}',
      '#panel-rating .rp-badge{color:var(--trk-meta);font-weight:700}',
      '#panel-rating .rp-zoom{display:inline-flex;align-items:center;gap:8px;font-size:12px;color:var(--trk-meta)}',
      '#panel-rating .rp-zoom input[type=range]{width:120px;margin:0;accent-color:#2e9e4f;cursor:pointer}',
      '#panel-rating .rp-zoom .rt-tbtn{min-width:56px;justify-content:center;padding:0 8px}',
      '#panel-rating .rp-head{display:flex;align-items:center;gap:6px 12px;flex-wrap:wrap;margin-bottom:8px}',
      '#panel-rating .rp-link{background:none;border:0;padding:0;font:inherit;color:var(--trk-accent);text-decoration:underline;cursor:pointer}',
      '#panel-rating .rp-scroll{overflow:auto;max-height:72vh;border:1px solid var(--trk-card-border);border-radius:10px;-webkit-overflow-scrolling:touch}',
      '#panel-rating .rp-table{border-collapse:separate;border-spacing:0;width:max-content;min-width:100%;font-size:calc(13px * var(--rp-z, 1));color:var(--trk-text)}',
      '#panel-rating .rp-table th,#panel-rating .rp-table td{border-bottom:1px solid var(--trk-card-border);border-right:1px solid var(--trk-card-border);padding:.45em .6em;vertical-align:top;text-align:left}',
      '#panel-rating .rp-table th:last-child,#panel-rating .rp-table td:last-child{border-right:0}',
      '#panel-rating .rp-table tbody tr:last-child td{border-bottom:0}',
      '#panel-rating .rp-table thead th{position:sticky;top:0;z-index:1;background:var(--trk-card-bg);padding:0;vertical-align:bottom;box-shadow:inset 0 -1px 0 var(--trk-card-border)}',
      '#panel-rating .rp-hbtn{display:flex;align-items:flex-end;gap:.3em;width:100%;min-height:100%;background:none;border:0;padding:.6em;font:inherit;font-weight:700;color:var(--trk-text);text-align:left;cursor:pointer;line-height:1.25}',
      '#panel-rating .rp-hbtn:hover,#panel-rating .rp-hbtn[aria-expanded="true"]{background:var(--trk-hover-row)}',
      '#panel-rating .rp-hbtn:focus-visible{outline:2px solid var(--trk-accent);outline-offset:-2px}',
      '#panel-rating .rp-ind{flex:none;font-size:.85em;color:var(--trk-meta);margin-left:auto}',
      '#panel-rating th.rp-sorted .rp-ind{color:var(--trk-accent)}',
      '#panel-rating th.rp-filtered .rp-ind::after{content:"";display:inline-block;width:.5em;height:.5em;margin-left:.25em;border-radius:50%;background:var(--trk-accent);vertical-align:middle}',
      '#panel-rating .rp-table td{white-space:pre-wrap;overflow-wrap:anywhere}',
      '#panel-rating .rp-table .rp-num{text-align:center;white-space:nowrap}',
      '#panel-rating .rp-table th.rp-num .rp-hbtn{justify-content:center}',
      '#panel-rating .rp-table .rp-w1{min-width:3.4em}',
      '#panel-rating .rp-table .rp-w2{min-width:8.5em;max-width:14em}',
      '#panel-rating .rp-table .rp-w3{min-width:16em;max-width:30em}',
      '#panel-rating .rp-table tbody tr:hover td{background:var(--trk-hover-row)}',
      '#panel-rating .rp-table td.rp-none{color:var(--trk-meta);text-align:left;padding:1.4em}',
      '#panel-rating .rp-more{display:inline-block;margin-left:.2em;padding:0 .4em;border:0;border-radius:.4em;background:var(--trk-hover-row);color:var(--trk-accent);font:inherit;font-weight:800;line-height:1.3;cursor:pointer}',
      '#panel-rating .rp-less{display:inline-block;margin-left:.4em;padding:0 .5em;border:1px solid var(--trk-card-border);border-radius:.4em;background:none;color:var(--trk-accent);font:inherit;font-size:.9em;line-height:1.4;cursor:pointer}',
      '#panel-rating .rp-more:focus-visible,#panel-rating .rp-less:focus-visible{outline:2px solid var(--trk-accent);outline-offset:1px}',
      '#panel-rating .rt-tip{position:fixed;z-index:10002;box-sizing:border-box;max-width:min(560px,calc(100vw - 16px));overflow:auto;padding:10px 12px;border-radius:10px;background:var(--trk-modal-bg,var(--trk-card-bg));color:var(--trk-text);border:1px solid var(--trk-card-border);box-shadow:0 10px 30px rgba(0,0,0,.35);font-size:13px;line-height:1.4;white-space:pre-wrap;overflow-wrap:anywhere}',
      '#panel-rating .rt-tip[hidden]{display:none}',
      '#panel-rating .rp-pop{position:fixed;z-index:10001;box-sizing:border-box;width:300px;max-width:calc(100vw - 16px);overflow:auto;display:flex;flex-direction:column;gap:6px;padding:12px;border-radius:12px;background:var(--trk-modal-bg,var(--trk-card-bg));color:var(--trk-text);border:1px solid var(--trk-card-border);box-shadow:0 12px 36px rgba(0,0,0,.35);font-size:13px}',
      '#panel-rating .rp-pop-cols{width:340px}',
      '#panel-rating .rp-pop-title{font-weight:700;overflow-wrap:anywhere}',
      '#panel-rating .rp-pop-sec{margin-top:4px;padding-top:8px;border-top:1px solid var(--trk-card-border);font-weight:700;font-size:12px;color:var(--trk-meta)}',
      '#panel-rating .rp-mi{display:flex;align-items:center;gap:8px;width:100%;box-sizing:border-box;padding:6px 8px;border:0;border-radius:8px;background:none;color:var(--trk-text);font:inherit;text-align:left;cursor:pointer}',
      '#panel-rating .rp-mi:hover{background:var(--trk-hover-row)}',
      '#panel-rating .rp-mi.on{background:var(--trk-hover-row);color:var(--trk-accent);font-weight:700}',
      '#panel-rating .rp-mi:focus-visible,#panel-rating .rp-pop input:focus-visible,#panel-rating .rp-pop button:focus-visible{outline:2px solid var(--trk-accent);outline-offset:-1px}',
      '#panel-rating .rp-search{width:100%;box-sizing:border-box;height:30px;padding:4px 10px;border:1px solid var(--trk-input-border);border-radius:8px;background:var(--trk-input-bg);color:var(--trk-text);font:inherit;font-size:12px}',
      '#panel-rating .rp-vals-act{display:flex;gap:14px;font-size:12px}',
      '#panel-rating .rp-vals{list-style:none;margin:0;padding:0;max-height:240px;overflow:auto;border:1px solid var(--trk-card-border);border-radius:8px}',
      '#panel-rating .rp-vals li[hidden]{display:none}',
      '#panel-rating .rp-vals label{display:flex;align-items:center;gap:8px;padding:4px 8px;cursor:pointer}',
      '#panel-rating .rp-vals label:hover{background:var(--trk-hover-row)}',
      '#panel-rating .rp-vt{flex:1 1 auto;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}',
      '#panel-rating .rp-cnt{flex:none;font-size:11px;color:var(--trk-meta)}',
      '#panel-rating .rp-novals{padding:8px;color:var(--trk-meta);font-size:12px}',
      '#panel-rating .rp-pop-foot{display:flex;justify-content:flex-end;gap:6px;flex-wrap:wrap;margin-top:4px}',
      '#panel-rating .rp-pop-hint{font-size:12px}',
      '#panel-rating .rp-cols{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:2px}',
      '#panel-rating .rp-ci{display:flex;align-items:center;gap:6px;padding:3px 6px;border-radius:8px;border:1px solid transparent;background:var(--trk-hover-row);cursor:grab}',
      '#panel-rating .rp-ci.off label span{color:var(--trk-meta);text-decoration:line-through}',
      '#panel-rating .rp-ci.dragging{opacity:.45}',
      '#panel-rating .rp-ci.drop-before{border-top-color:var(--trk-accent)}',
      '#panel-rating .rp-ci.drop-after{border-bottom-color:var(--trk-accent)}',
      '#panel-rating .rp-ci label{flex:1 1 auto;min-width:0;display:flex;align-items:center;gap:8px;cursor:pointer;overflow-wrap:anywhere}',
      '#panel-rating .rp-grip{flex:none;color:var(--trk-meta);letter-spacing:-3px;font-size:12px;user-select:none}',
      '#panel-rating .rp-mv{flex:none;width:26px;height:24px;border:1px solid var(--trk-card-border);border-radius:6px;background:var(--trk-card-bg);color:var(--trk-text);font:inherit;cursor:pointer;padding:0}',
      '#panel-rating .rp-mv[disabled]{opacity:.35;cursor:default}'
    ].join('\n');
    document.head.appendChild(s);
})();

var SEASONS = { 'зима': 0, 'весна': 1, 'лето': 2, 'осень': 3 };
var RE_DATE = /^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:\s+(\d{1,2}):(\d{2}))?$/;
var RE_SEASON = /^(зима|весна|лето|осень)\s+(\d{4})$/i;
var LS_KEY = 'trk.rating.projects.v1';        // порядок/скрытие столбцов и масштаб — в браузере
var CUT_WORDS = { 'название проекта': 4, 'комментарий': 6 };  // слов в свёрнутой ячейке
var CUT_LONG = 90;                             // прочие столбцы с очень длинным текстом — символов
var ZOOM = { min: 0, max: 100 };               // масштаб, %: 100 — обычный шрифт 13 px, 0 — половина (6,5 px)
function zoomScale(z){ return 0.5 + z / 200; }
function dict(){ return Object.create(null); }
var proj = { src: null, cols: [], idx: dict(), kinds: [], width: [], cut: [], cutW: [], rows: [], edit: false, pend: dict(), ed: null, saving: false,
    sort: { name: '', dir: 0 }, filters: dict(), open: dict(), order: [], hidden: dict(), zoom: 100, collapsed: false, menu: null, drag: null };

function norm(s){ return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase(); }
(function loadPrefs(){
    try {
        var p = JSON.parse(localStorage.getItem(LS_KEY) || '{}') || {};
        if (Array.isArray(p.order)) proj.order = p.order.filter(function(x){ return typeof x === 'string'; });
        if (Array.isArray(p.hidden)) p.hidden.forEach(function(x){ if (typeof x === 'string') proj.hidden[x] = true; });
        var z = p.zoomPct;  // прежнее поле zoom (60–150%) не переносится: шкала другая
        if (typeof z === 'number' && z >= ZOOM.min && z <= ZOOM.max) proj.zoom = Math.round(z);
        proj.collapsed = p.collapsed === true;
    } catch (e) {}
})();
function savePrefs(){
    try { localStorage.setItem(LS_KEY, JSON.stringify({ order: proj.order, hidden: Object.keys(proj.hidden), zoomPct: proj.zoom, collapsed: !!proj.collapsed })); } catch (e) {}
}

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
function fmtCell(v){
    if (v == null) return '';
    if (typeof v === 'number') return Number.isInteger(v) ? String(v) : v.toLocaleString('ru-RU', { maximumFractionDigits: 6 });
    return String(v);
}
function valKey(t){ return String(t).trim() ? t : ''; }
function prepProjects(p){
    var raw = p.columns || [], rows = p.rows || [], seen = dict();
    proj.cols = raw.map(function(n){  // одинаковые заголовки различаем: «Имя (2)»
        var name = String(n == null ? '' : n).trim() || 'Столбец', k = name, c = 2;
        while (seen[k]) k = name + ' (' + (c++) + ')';
        seen[k] = true;
        return k;
    });
    proj.idx = dict();
    proj.cols.forEach(function(n, j){ proj.idx[n] = j; });
    proj.kinds = proj.cols.map(function(_, j){
        var cnt = { number: 0, date: 0, season: 0, text: 0 }, n = 0, maxLen = 0;
        rows.forEach(function(r){
            var k = cellKind(r[j]);
            if (!k) return;
            cnt[k]++; n++;
            maxLen = Math.max(maxLen, String(r[j]).length);
        });
        var best = ['number', 'date', 'season'].sort(function(a, b){ return cnt[b] - cnt[a]; })[0];
        proj.cutW[j] = CUT_WORDS[norm(raw[j])] || 0;
        proj.cut[j] = proj.cutW[j] ? 0 : (maxLen > 120 ? CUT_LONG : 0);
        proj.width[j] = norm(raw[j]) === '№' ? 0 :
            (proj.cut[j] || proj.cutW[j]) ? 3 : (maxLen > 8 || String(raw[j]).length > 12) ? 2 : 1;
        return (n && cnt[best] * 2 >= n) ? best : 'text';
    });
    proj.rows = rows.map(function(r, i){
        return { i: i, cells: r,
            text: proj.cols.map(function(_, j){ return fmtCell(r[j]); }),
            keys: proj.cols.map(function(_, j){
                var v = r[j];
                if (v == null || String(v).trim() === '') return [2, 0, ''];
                var k = cellKey(v, proj.kinds[j]);
                return k == null ? [1, 0, String(v)] : [0, k, ''];
            }) };
    });
    proj.open = dict();
    var order = proj.order.filter(function(n){ return n in proj.idx; });
    proj.cols.forEach(function(n, j){  // новый столбец встаёт за своим соседом слева из файла, а не в конец
        if (order.indexOf(n) >= 0) return;
        var at = 0;
        for (var q = j - 1; q >= 0; q--) { var pos = order.indexOf(proj.cols[q]); if (pos >= 0) { at = pos + 1; break; } }
        order.splice(at, 0, n);
    });
    proj.order = order;
    if (!(proj.sort.name in proj.idx)) proj.sort = { name: '', dir: 0 };
    Object.keys(proj.filters).forEach(function(n){ if (!(n in proj.idx)) delete proj.filters[n]; });
    if (!visCols().length) proj.hidden = dict();
}
function visCols(){
    return proj.order.filter(function(n){ return !proj.hidden[n]; }).map(function(n){ return proj.idx[n]; });
}
function activeFilters(){
    return Object.keys(proj.filters).filter(function(n){ var f = proj.filters[n]; return f && (f.nonEmpty || f.values); });
}
function passes(r){
    var names = Object.keys(proj.filters);
    for (var k = 0; k < names.length; k++) {
        var f = proj.filters[names[k]], t = valKey(r.text[proj.idx[names[k]]]);
        if (f.nonEmpty && !t) return false;
        if (f.values && !(t in f.values)) return false;
    }
    return true;
}
function cmpKeys(x, y){
    if (x[0] !== y[0]) return x[0] - y[0];
    return x[0] === 0 ? x[1] - y[1] : x[0] === 1 ? x[2].localeCompare(y[2], 'ru', { numeric: true, sensitivity: 'base' }) : 0;
}
function viewRows(){
    var list = proj.rows.filter(passes);
    var c = proj.idx[proj.sort.name], dir = proj.sort.dir;
    if (c == null || !dir) return list;
    list.sort(function(a, b){
        var x = a.keys[c], y = b.keys[c];
        if (x[0] !== y[0]) return x[0] - y[0];  // пустые ячейки всегда внизу
        return (cmpKeys(x, y) * dir) || (a.i - b.i);
    });
    return list;
}
function colCls(j){ return 'rp-w' + proj.width[j] + (proj.kinds[j] === 'number' ? ' rp-num' : ''); }
function editable(j){ var sc = proj.src && proj.src.src_cols; return !!(sc && sc[j] != null); }
function cellText(r, j){ var k = r.i + ':' + j; return k in proj.pend ? proj.pend[k] : r.text[j]; }
function cellInner(r, j){
    var t = cellText(r, j), lim = proj.cut[j], lw = proj.cutW[j];
    if (!lim && !lw) return esc(t);
    var flat = t.replace(/\s+/g, ' ').trim(), prev;
    if (lw) {  // «Название проекта» — 4 слова, «Комментарий» — 6 слов
        var words = flat ? flat.split(' ') : [];
        if (words.length <= lw) return esc(t);
    } else if (flat.length <= lim) return esc(t);
    if (proj.open[r.i + ':' + j]) {
        return '<div class="rp-full">' + esc(t) + '<button type="button" class="rp-less" aria-expanded="true" title="Свернуть текст">Скрыть</button></div>';
    }
    if (lw) prev = words.slice(0, lw).join(' ');
    else { var sp = flat.lastIndexOf(' ', lim), cut = sp > lim * 0.6 ? sp : lim; prev = flat.slice(0, cut); }
    prev = prev.replace(/[\s,.;:\u2013\u2014-]+$/, '');
    return '<div class="rp-cut"><span class="rp-prev">' + esc(prev) + '</span>' +
        '<button type="button" class="rp-more" aria-expanded="false" aria-label="Показать текст полностью" title="Показать полностью">…</button></div>';
}
function projBody(list, vis){
    return list.map(function(r){
        return '<tr data-i="' + r.i + '">' + vis.map(function(j){
            var dirty = (r.i + ':' + j) in proj.pend;
            return '<td data-c="' + j + '" class="' + colCls(j) + (proj.edit && editable(j) ? ' rp-editable' : '') + (dirty ? ' rp-dirty' : '') + '">' + cellInner(r, j) + '</td>';
        }).join('') + '</tr>';
    }).join('');
}
function projHead(vis){
    return '<tr>' + vis.map(function(j){
        var name = proj.cols[j], sorted = proj.sort.name === name && proj.sort.dir;
        var f = proj.filters[name], filtered = !!(f && (f.nonEmpty || f.values));
        var aria = sorted ? (proj.sort.dir > 0 ? 'ascending' : 'descending') : 'none';
        var ind = sorted ? (proj.sort.dir > 0 ? '▲' : '▼') : '▾';
        var open = !!(proj.menu && proj.menu.type === 'col' && proj.menu.name === name);
        return '<th class="' + colCls(j) + (sorted ? ' rp-sorted' : '') + (filtered ? ' rp-filtered' : '') + '" aria-sort="' + aria + '">' +
            '<button type="button" class="rp-hbtn" data-col="' + j + '" aria-haspopup="dialog" aria-expanded="' + open + '"' +
            ' title="Сортировка и фильтр: ' + esc(name) + (filtered ? ' (фильтр включён)' : '') + '">' +
            '<span>' + esc(name) + '</span><span class="rp-ind" aria-hidden="true">' + ind + '</span></button></th>';
    }).join('') + '</tr>';
}
function projMetaHtml(shown){
    var total = proj.rows.length, all = (proj.src && proj.src.total) || total, nf = activeFilters().length;
    var s = esc('Строк: ' + shown + (shown !== total ? ' из ' + total : '') +
        (all > total ? ' (в файле ' + all + ', загружены первые ' + total + ')' : ''));
    if (nf) return s + ' · фильтров: ' + nf + ' · <button type="button" class="rp-link" id="rpResetFilters">Сбросить фильтры</button>';
    if (proj.edit) return s + esc(' · правка: нажмите на ячейку; Enter — сохранить, Shift+Enter — новая строка, Esc — отменить');
    return s;
}
function renderProjTools(){
    var t = byId('ratingProjectsTools');
    if (!t || byId('rpColsBtn')) return;
    t.innerHTML = '<button type="button" class="rt-tbtn rt-primary" id="rpEditSave" hidden disabled>Сохранить</button>' +
        '<button type="button" class="rt-ibtn" id="rpEdit" hidden aria-pressed="false" aria-label="Режим редактирования таблицы" title="Режим редактирования: правки сохраняются в файл таблицы">' + ICON_PENCIL + '</button>' +
        '<button type="button" class="rt-tbtn" id="rpColsBtn" aria-haspopup="dialog" aria-expanded="false" title="Какие колонки показывать и в каком порядке">' +
        '☰ Колонки <span class="rp-badge" id="rpColsBadge"></span></button>' +
        '<div class="rp-zoom"><label for="rpZoom">Масштаб</label>' +
        '<input type="range" id="rpZoom" min="' + ZOOM.min + '" max="' + ZOOM.max + '" step="10" value="' + proj.zoom + '">' +
        '<span class="rp-znum"><input type="number" id="rpZoomNum" min="' + ZOOM.min + '" max="' + ZOOM.max + '" step="1" inputmode="numeric" value="' + proj.zoom + '" aria-label="Масштаб таблицы, %">%</span></div>';
    syncEditUi();
}
function syncEditUi(){
    var b = byId('rpEdit'), sv = byId('rpEditSave'), d = st.data;
    if (!b) return;
    var can = !!(d && d.can_edit_path && proj.src && proj.src.src_cols);
    if (!can && proj.edit) { proj.edit = false; proj.pend = dict(); proj.ed = null; }
    b.hidden = !can;
    b.classList.toggle('on', proj.edit);
    b.setAttribute('aria-pressed', proj.edit ? 'true' : 'false');
    b.title = proj.edit ? 'Выйти из режима редактирования' : 'Режим редактирования: правки сохраняются в файл таблицы';
    var n = Object.keys(proj.pend).length, e = proj.ed;
    if (e && !((e.i + ':' + e.j) in proj.pend) && e.ta.value.replace(/\r\n?/g, '\n').trim() !== String(proj.rows[e.i].text[e.j]).trim()) n++;  // открытая ячейка уже изменена
    sv.hidden = !proj.edit;
    sv.disabled = !n || proj.saving;
    sv.textContent = proj.saving ? 'Сохранение…' : 'Сохранить' + (n ? ' (' + n + ')' : '');
    var c = byId('rpCollapse'), card = c && c.closest('.rp-card');
    if (card) card.classList.toggle('rp-editing', proj.edit);
}
function updateColsBadge(){
    var b = byId('rpColsBadge');
    if (b) b.textContent = proj.cols.length ? visCols().length + '/' + proj.cols.length : '';
}
function setZoom(z, keepNum){
    z = Math.max(ZOOM.min, Math.min(ZOOM.max, Math.round(+z)));
    if (!isFinite(z)) return;
    proj.zoom = z; savePrefs(); hideTip();
    var box = byId('ratingProjects'); if (box) box.style.setProperty('--rp-z', String(zoomScale(z)));
    var r = byId('rpZoom'); if (r && +r.value !== z) r.value = z;
    var v = byId('rpZoomNum'); if (v && !keepNum && v.value !== String(z)) v.value = z;
}
/* сворачивание «Таблицы текущих проектов»: шапка остаётся, таблица и её инструменты скрываются */
function applyCollapse(){
    var b = byId('rpCollapse'), card = b && b.closest('.rp-card');
    if (!card) return;
    card.classList.toggle('rp-collapsed', !!proj.collapsed);
    b.setAttribute('aria-expanded', proj.collapsed ? 'false' : 'true');
    b.title = proj.collapsed ? 'Развернуть таблицу' : 'Свернуть таблицу';
    var s = byId('rpCollapsedSum'), n = proj.rows.length;
    if (s) { s.textContent = n ? 'строк: ' + n : ''; s.hidden = !proj.collapsed || !n; }
}
function toggleCollapse(){
    proj.collapsed = !proj.collapsed;
    if (proj.collapsed) { closePop(false); hideTip(); }
    savePrefs(); applyCollapse();
}
function renderProjects(){
    var box = byId('ratingProjects');
    if (!box) return;
    renderProjTools();
    applyCollapse();
    box.style.setProperty('--rp-z', String(zoomScale(proj.zoom)));
    var d = st.data, msg = '';
    var p = d && d.projects;
    if (!d) msg = '<div class="rt-empty">Загрузка…</div>';
    else if (d.file_error) msg = '<div class="rt-empty rt-error">' + esc(d.file_error) + '</div>';
    else if (!p) msg = '<div class="rt-empty">Нет данных о проектах</div>';
    else if (p.error) msg = '<div class="rt-empty rt-error">' + esc(p.error) + '</div>';
    if (msg) { closePop(false); hideTip(); box.innerHTML = msg; return; }
    if (p !== proj.src) { proj.src = p; closePop(false); proj.pend = dict(); proj.ed = null; prepProjects(p); }
    syncEditUi();
    if (!proj.cols.length || !proj.rows.length) {
        box.innerHTML = '<div class="rt-empty">На листе «Данные для расчета QlikSense» нет строк с данными</div>';
        updateColsBadge();
        return;
    }
    box.innerHTML = '<div class="rp-head"><div class="rt-meta" id="ratingProjectsMeta"></div></div>' +
        '<div class="rp-scroll" id="ratingProjectsScroll"><table class="rp-table"><thead></thead><tbody></tbody></table></div>';
    refreshProjects();
}
function refreshProjects(){
    var sc = byId('ratingProjectsScroll'), t = sc && sc.querySelector('table');
    if (!t) { renderProjects(); return; }
    hideTip();
    var top = sc.scrollTop, left = sc.scrollLeft, vis = visCols(), list = viewRows();
    t.tHead.innerHTML = projHead(vis);
    t.tBodies[0].innerHTML = list.length ? projBody(list, vis) :
        '<tr><td class="rp-none" colspan="' + vis.length + '">Нет строк, подходящих под выбранные фильтры</td></tr>';
    var m = byId('ratingProjectsMeta'); if (m) m.innerHTML = projMetaHtml(list.length);
    sc.scrollTop = top; sc.scrollLeft = left;
    proj.ed = null;
    updateColsBadge();
    applyCollapse();
    syncEditUi();
}

/* ---- режим редактирования (кнопка-карандаш, только admin) ----
   Ячейка -> поле ввода; Enter — сохранить все правки в файл, Shift+Enter — новая строка, Esc — отменить ячейку.
   Ушёл фокус — правка остаётся несохранённой (ячейка подсвечена), «Сохранить (N)» пишет их все. */
function toggleEdit(){
    if (proj.saving) return;
    if (proj.edit) {
        commitEditor(false);
        var n = Object.keys(proj.pend).length;
        if (n && !confirm('Несохранённых правок: ' + n + '. Выйти без сохранения?')) return;
        proj.pend = dict();
    }
    proj.edit = !proj.edit;
    closePop(false); hideTip();
    refreshProjects();
}
function openEditor(td){
    var tr = td.parentNode, i = +tr.getAttribute('data-i'), j = +td.getAttribute('data-c'), r = proj.rows[i];
    if (!r || !editable(j)) return;
    if (proj.ed && proj.ed.td === td) return;
    commitEditor(false);
    hideTip();
    var val = cellText(r, j), lines = Math.min(8, Math.max(1, val.split('\n').length, Math.ceil(val.length / 40)));
    td.classList.add('rp-editing-cell');
    td.innerHTML = '<textarea class="rp-ed" rows="' + lines + '" aria-label="' + esc(proj.cols[j]) + '" spellcheck="false"></textarea>';
    var ta = td.querySelector('textarea');
    ta.value = val;
    proj.ed = { td: td, i: i, j: j, ta: ta };
    ta.addEventListener('input', syncEditUi);
    ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length);
}
function commitEditor(cancel){  // поле ввода -> правка в proj.pend (или отмена), ячейка снова текстом
    var e = proj.ed;
    if (!e) return;
    proj.ed = null;
    var r = proj.rows[e.i], k = e.i + ':' + e.j;
    if (!cancel) {
        var v = e.ta.value.replace(/\r\n?/g, '\n');
        if (v.trim() === String(r.text[e.j]).trim()) delete proj.pend[k]; else proj.pend[k] = v;
    }
    if (document.contains(e.td)) {
        e.td.classList.remove('rp-editing-cell');
        e.td.classList.toggle('rp-dirty', k in proj.pend);
        e.td.innerHTML = cellInner(r, e.j);
    }
    syncEditUi();
}
function saveEdits(){
    commitEditor(false);
    var keys = Object.keys(proj.pend);
    if (!keys.length || proj.saving || !proj.src) return;
    var srcKeys = proj.src.keys || [];
    var edits = keys.map(function(k){
        var p = k.split(':'), i = +p[0], j = +p[1];
        return { k: srcKeys[i], j: j, name: (proj.src.columns || [])[j], value: proj.pend[k] };
    });
    proj.saving = true; syncEditUi();
    window.trkApiJson('/api/plugins/rating/cells', { method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ version: st.version, edits: edits }), label: 'Сохранение таблицы' })
        .then(function(d){
            if (!d || !d.success) throw new Error((d && d.error) || 'Ошибка сохранения');
            proj.pend = dict(); proj.saving = false;
            load(true);  // оба графика и таблица — из перечитанного файла
            if (window.trkNotify) window.trkNotify(d.saved ? '✅ Сохранено ячеек: ' + d.saved + ', графики обновлены' : 'Изменений нет', 'success');
        })
        .catch(function(err){
            proj.saving = false;
            var msg = String(err && err.message || err), conflict = /^HTTP 409/.test(msg);
            msg = msg.replace(/^HTTP \d+ — /, '');
            if (conflict) { proj.pend = dict(); load(true); }  // файл изменился: правки не применимы
            syncEditUi();
            if (window.trkNotify) window.trkNotify('❌ ' + msg, 'error');
        });
}

/* ---- всплывающие окна таблицы: меню столбца и выбор колонок ---- */
function menuOpener(m){
    if (!m) return null;
    if (m.type === 'cols') return byId('rpColsBtn');
    return document.querySelector('#ratingProjects .rp-hbtn[data-col="' + proj.idx[m.name] + '"]');
}
function closePop(restore){
    var m = proj.menu;
    if (!m) return;
    proj.menu = null;
    if (m.el && m.el.parentNode) m.el.parentNode.removeChild(m.el);
    var op = menuOpener(m);
    if (op) { op.setAttribute('aria-expanded', 'false'); if (restore) op.focus({ preventScroll: true }); }
}
function placePop(){
    var m = proj.menu, op = menuOpener(m);
    if (!m || !op) return;
    var el = m.el, r = op.getBoundingClientRect(), vw = document.documentElement.clientWidth, vh = window.innerHeight;
    el.style.maxHeight = Math.max(220, vh - 16) + 'px';
    var w = el.offsetWidth, h = el.offsetHeight;
    var left = m.type === 'cols' ? r.right - w : r.left;
    var top = r.bottom + 4;
    if (top + h > vh - 8) top = r.top - h - 4 >= 8 ? r.top - h - 4 : Math.max(8, vh - h - 8);
    el.style.left = Math.max(8, Math.min(left, vw - w - 8)) + 'px';
    el.style.top = top + 'px';
}
function openPop(type, name, label, html, opener){
    closePop(false);
    hideTip();
    var p = panel();
    if (!p) return null;
    var el = document.createElement('div');
    el.className = 'rp-pop rp-pop-' + type;
    el.setAttribute('role', 'dialog');
    el.setAttribute('aria-label', label);
    el.innerHTML = html;
    p.appendChild(el);
    proj.menu = { type: type, name: name, el: el };
    opener.setAttribute('aria-expanded', 'true');
    placePop();
    return el;
}
function getFilter(name){ return proj.filters[name] || (proj.filters[name] = { nonEmpty: false, values: null }); }
function tidyFilter(name){
    var f = proj.filters[name];
    if (f && !f.nonEmpty && !f.values) delete proj.filters[name];
}
function colValues(j){
    var map = dict(), list = [];
    proj.rows.forEach(function(r){
        var t = valKey(r.text[j]);
        if (!(t in map)) { map[t] = { t: t, n: 0, key: r.keys[j] }; list.push(map[t]); }
        map[t].n++;
    });
    list.sort(function(a, b){
        if (!a.t || !b.t) return a.t ? -1 : b.t ? 1 : 0;
        return cmpKeys(a.key, b.key) || a.t.localeCompare(b.t, 'ru');
    });
    return list;
}
function shortText(t){ var f = t.replace(/\s+/g, ' ').trim(); return f.length > 120 ? f.slice(0, 120) + '…' : f; }
function openColMenu(btn){
    var j = +btn.getAttribute('data-col'), name = proj.cols[j];
    if (name == null) return;
    if (proj.menu && proj.menu.type === 'col' && proj.menu.name === name) { closePop(true); return; }
    var vals = colValues(j);
    var html = '<div class="rp-pop-title">' + esc(name) + '</div>' +
        '<button type="button" class="rp-mi" data-act="asc">▲ По возрастанию</button>' +
        '<button type="button" class="rp-mi" data-act="desc">▼ По убыванию</button>' +
        '<label class="rp-mi"><input type="checkbox" data-act="nonempty"> Без пропусков</label>' +
        '<div class="rp-pop-sec">Конкретные значения</div>' +
        '<input type="search" class="rp-search" placeholder="Поиск значения…" aria-label="Поиск значения" autocomplete="off" spellcheck="false">' +
        '<div class="rp-vals-act"><button type="button" class="rp-link" data-act="selall">Выбрать все</button>' +
        '<button type="button" class="rp-link" data-act="selnone">Снять все</button></div>' +
        '<ul class="rp-vals">' + vals.map(function(v, k){
            var label = v.t ? shortText(v.t) : '(пусто)';
            return '<li data-k="' + k + '"><label' + (v.t.length > 120 ? ' title="' + esc(v.t.slice(0, 600)) + '"' : '') + '>' +
                '<input type="checkbox" data-v="' + k + '"><span class="rp-vt">' + esc(label) + '</span>' +
                '<span class="rp-cnt">' + v.n + '</span></label></li>';
        }).join('') + '</ul><div class="rp-novals" hidden>Ничего не найдено</div>' +
        '<div class="rp-pop-foot"><button type="button" class="rt-tbtn" data-act="clear">Сбросить</button>' +
        '<button type="button" class="rt-tbtn rt-primary" data-act="close">Готово</button></div>';
    var el = openPop('col', name, 'Столбец «' + name + '»: сортировка и фильтр', html, btn);
    if (!el) return;
    proj.menu.vals = vals;
    syncColMenu();
    var first = el.querySelector('.rp-mi'); if (first) first.focus({ preventScroll: true });
}
function searchQuery(){ var i = proj.menu && proj.menu.el.querySelector('.rp-search'); return i ? norm(i.value) : ''; }
function matchingVals(){
    var q = searchQuery();
    return proj.menu.vals.filter(function(v){ return !q || norm(v.t || '(пусто)').indexOf(q) >= 0; });
}
function syncColMenu(){
    var m = proj.menu;
    if (!m || m.type !== 'col') return;
    var f = proj.filters[m.name], el = m.el, q = searchQuery();
    ['asc', 'desc'].forEach(function(a){
        var b = el.querySelector('[data-act="' + a + '"]');
        var on = proj.sort.name === m.name && proj.sort.dir === (a === 'asc' ? 1 : -1);
        b.classList.toggle('on', on); b.setAttribute('aria-pressed', on ? 'true' : 'false');
    });
    el.querySelector('[data-act="nonempty"]').checked = !!(f && f.nonEmpty);
    var shown = 0;
    Array.prototype.forEach.call(el.querySelectorAll('.rp-vals li'), function(li){
        var v = m.vals[+li.getAttribute('data-k')];
        var hit = !q || norm(v.t || '(пусто)').indexOf(q) >= 0;
        li.hidden = !hit; if (hit) shown++;
        li.querySelector('input').checked = !(f && f.values) || (v.t in f.values);
    });
    el.querySelector('.rp-novals').hidden = shown > 0;
    el.querySelector('[data-act="selall"]').textContent = q ? 'Выбрать найденные' : 'Выбрать все';
    el.querySelector('[data-act="selnone"]').textContent = q ? 'Снять найденные' : 'Снять все';
}
function setValues(name, sel){  // sel — набор выбранных значений; все выбраны -> фильтра нет
    var f = getFilter(name), all = proj.menu.vals;
    f.values = all.every(function(v){ return v.t in sel; }) ? null : sel;
    tidyFilter(name);
    refreshProjects(); syncColMenu();
}
function currentSel(name){
    var f = proj.filters[name], sel = dict();
    proj.menu.vals.forEach(function(v){ if (!(f && f.values) || (v.t in f.values)) sel[v.t] = true; });
    return sel;
}
function colMenuAction(act, target){
    var name = proj.menu.name;
    if (act === 'asc' || act === 'desc') {
        var dir = act === 'asc' ? 1 : -1;
        proj.sort = (proj.sort.name === name && proj.sort.dir === dir) ? { name: '', dir: 0 } : { name: name, dir: dir };
        refreshProjects(); closePop(true);
    } else if (act === 'nonempty') {
        getFilter(name).nonEmpty = !!target.checked; tidyFilter(name);
        refreshProjects(); syncColMenu();
    } else if (act === 'selall' || act === 'selnone') {
        var sel = currentSel(name), q = searchQuery(), hits = matchingVals();
        if (act === 'selall') {
            if (q) { sel = dict(); hits.forEach(function(v){ sel[v.t] = true; }); }   // только найденные
            else proj.menu.vals.forEach(function(v){ sel[v.t] = true; });
        } else if (q) hits.forEach(function(v){ delete sel[v.t]; });
        else sel = dict();
        setValues(name, sel);
    } else if (act === 'clear') {
        delete proj.filters[name];
        if (proj.sort.name === name) proj.sort = { name: '', dir: 0 };
        var s = proj.menu.el.querySelector('.rp-search'); if (s) s.value = '';
        refreshProjects(); syncColMenu();
    } else if (act === 'close') closePop(true);
}
function colsListHtml(){
    var nVis = visCols().length, last = proj.order.length - 1;
    return proj.order.map(function(n, k){
        var on = !proj.hidden[n];
        return '<li class="rp-ci' + (on ? '' : ' off') + '" draggable="true" data-k="' + k + '">' +
            '<span class="rp-grip" aria-hidden="true">⋮⋮</span>' +
            '<label><input type="checkbox" data-k="' + k + '"' + (on ? ' checked' : '') + (on && nVis <= 1 ? ' disabled title="Нужна хотя бы одна колонка"' : '') + '>' +
            '<span>' + esc(n) + '</span></label>' +
            '<button type="button" class="rp-mv" data-k="' + k + '" data-d="-1" aria-label="Выше: ' + esc(n) + '"' + (k === 0 ? ' disabled' : '') + '>↑</button>' +
            '<button type="button" class="rp-mv" data-k="' + k + '" data-d="1" aria-label="Ниже: ' + esc(n) + '"' + (k === last ? ' disabled' : '') + '>↓</button></li>';
    }).join('');
}
function openColsPop(btn){
    if (proj.menu && proj.menu.type === 'cols') { closePop(true); return; }
    if (!proj.cols.length) return;
    var html = '<div class="rp-pop-title">Колонки таблицы</div>' +
        '<div class="rt-meta rp-pop-hint">Галочка — показывать колонку. Порядок — перетащите плашку или нажмите ↑ ↓.</div>' +
        '<ul class="rp-cols">' + colsListHtml() + '</ul>' +
        '<div class="rp-pop-foot"><button type="button" class="rt-tbtn" data-act="showall">Показать все</button>' +
        '<button type="button" class="rt-tbtn" data-act="resetorder">Исходный порядок</button>' +
        '<button type="button" class="rt-tbtn rt-primary" data-act="close">Готово</button></div>';
    var el = openPop('cols', '', 'Колонки таблицы', html, btn);
    var f = el && el.querySelector('.rp-cols input:not([disabled])'); if (f) f.focus({ preventScroll: true });
}
function colsChanged(focusSel){
    savePrefs(); refreshProjects();
    var m = proj.menu, ul = m && m.type === 'cols' && m.el.querySelector('.rp-cols');
    if (!ul) return;
    ul.innerHTML = colsListHtml();
    var f = focusSel && ul.querySelector(focusSel);
    if (f && f.disabled) f = ul.querySelector(focusSel.replace(/\[data-d="[^"]*"\]/, ''));
    if (f) f.focus({ preventScroll: true });
}
function dropColumnState(n){
    delete proj.filters[n];
    if (proj.sort.name === n) proj.sort = { name: '', dir: 0 };
}
function moveCol(from, to){
    if (from === to || from < 0 || to < 0 || from >= proj.order.length || to >= proj.order.length) return false;
    var n = proj.order.splice(from, 1)[0];
    proj.order.splice(to, 0, n);
    return true;
}
function colsAction(act, target){
    if (act === 'showall') { proj.hidden = dict(); colsChanged(); }
    else if (act === 'resetorder') { proj.order = proj.cols.slice(); colsChanged(); }
    else if (act === 'close') closePop(true);
    else if (act === 'toggle') {
        var n = proj.order[+target.getAttribute('data-k')];
        if (n == null) return;
        if (target.checked) delete proj.hidden[n];
        else if (visCols().length > 1) { proj.hidden[n] = true; dropColumnState(n); }
        colsChanged('input[data-k="' + target.getAttribute('data-k') + '"]');
    } else if (act === 'move') {
        var k = +target.getAttribute('data-k'), d = +target.getAttribute('data-d');
        if (moveCol(k, k + d)) colsChanged('.rp-mv[data-k="' + (k + d) + '"][data-d="' + d + '"]');
    }
}

/* ---- облачко с полным текстом при наведении на сокращённую ячейку ---- */
var tip = { el: null, timer: 0, hideTimer: 0, cell: null };
function tipEl(){
    if (tip.el && document.contains(tip.el)) return tip.el;
    var p = panel();
    if (!p) return null;
    var el = document.createElement('div');
    el.className = 'rt-tip'; el.id = 'ratingTip'; el.setAttribute('role', 'tooltip'); el.hidden = true;
    el.addEventListener('mouseenter', function(){ clearTimeout(tip.hideTimer); });
    el.addEventListener('mouseleave', scheduleHide);
    p.appendChild(el);
    tip.el = el;
    return el;
}
function hideTip(){
    clearTimeout(tip.timer); clearTimeout(tip.hideTimer);
    tip.cell = null;
    if (tip.el) tip.el.hidden = true;
}
function scheduleHide(){ clearTimeout(tip.timer); clearTimeout(tip.hideTimer); tip.hideTimer = setTimeout(hideTip, 200); }
function showTip(cut){
    var td = cut.closest('td'), tr = td && td.parentNode;
    var r = tr && proj.rows[+tr.getAttribute('data-i')], j = td ? +td.getAttribute('data-c') : -1;
    var el = r && tipEl();
    if (!el) return;
    el.textContent = r.text[j];
    el.hidden = false; el.scrollTop = 0;
    var rc = cut.getBoundingClientRect(), vw = document.documentElement.clientWidth, vh = window.innerHeight;
    el.style.maxHeight = (vh - 16) + 'px';
    var w = el.offsetWidth, h = el.offsetHeight;
    var top = rc.bottom + 6;
    if (top + h > vh - 8) top = rc.top - h - 6 >= 8 ? rc.top - h - 6 : Math.max(8, vh - h - 8);
    el.style.left = Math.max(8, Math.min(rc.left, vw - w - 8)) + 'px';
    el.style.top = top + 'px';
    tip.cell = cut;
}
document.addEventListener('mouseover', function(e){
    var cut = e.target && e.target.closest && e.target.closest('#ratingProjects .rp-cut');
    if (!cut) return;
    clearTimeout(tip.hideTimer);
    if (tip.cell === cut && tip.el && !tip.el.hidden) return;
    clearTimeout(tip.timer);
    tip.timer = setTimeout(function(){ if (document.contains(cut)) showTip(cut); }, 250);
});
document.addEventListener('mouseout', function(e){
    var cut = e.target && e.target.closest && e.target.closest('#ratingProjects .rp-cut');
    if (!cut || (e.relatedTarget && cut.contains(e.relatedTarget))) return;
    clearTimeout(tip.timer);
    if (tip.cell) scheduleHide();
});

/* ---- события таблицы ---- */
document.addEventListener('click', function(e){
    var t = e.target;
    if (!t || !t.closest) return;
    var m = proj.menu;
    if (m && m.el.contains(t)) {
        var b = t.closest('button[data-act]');
        if (m.type === 'col' && b) colMenuAction(b.getAttribute('data-act'), b);
        if (m.type === 'cols') {
            if (b) colsAction(b.getAttribute('data-act'), b);
            else if (t.closest('.rp-mv')) colsAction('move', t.closest('.rp-mv'));
        }
        return;
    }
    var hb = t.closest('#ratingProjects .rp-hbtn');
    if (hb) { openColMenu(hb); return; }
    if (t.closest('#rpColsBtn')) { openColsPop(byId('rpColsBtn')); return; }
    if (m) closePop(false);
    if (t.closest('#rpEdit')) { toggleEdit(); return; }
    if (t.closest('#rpEditSave')) { saveEdits(); return; }
    if (proj.edit) {
        var etd = t.closest('#ratingProjects td.rp-editable');
        if (etd) { if (!t.closest('textarea')) openEditor(etd); return; }
    }
    if (t.closest('#rpResetFilters')) { proj.filters = dict(); refreshProjects(); return; }
    var mb = t.closest('#ratingProjects .rp-more, #ratingProjects .rp-less');
    if (mb) {
        var td = mb.closest('td'), tr = td.parentNode;
        var i = +tr.getAttribute('data-i'), j = +td.getAttribute('data-c'), key = i + ':' + j;
        if (proj.open[key]) delete proj.open[key]; else proj.open[key] = true;
        hideTip();
        td.innerHTML = cellInner(proj.rows[i], j);
        var nb = td.querySelector('.rp-more, .rp-less'); if (nb) nb.focus({ preventScroll: true });
    }
});
document.addEventListener('focusout', function(e){
    var ed = proj.ed;
    if (!ed || e.target !== ed.ta) return;
    var to = e.relatedTarget;
    if (to && to.id === 'rpEditSave') return;  // «Сохранить» сам заберёт значение
    setTimeout(function(){ if (proj.ed === ed) commitEditor(false); }, 0);
});
document.addEventListener('change', function(e){
    var t = e.target, m = proj.menu;
    if (t && t.id === 'rpZoomNum') { setZoom(t.value === '' ? proj.zoom : +t.value); return; }
    if (!t || !m || !m.el.contains(t) || t.type !== 'checkbox') return;
    if (m.type === 'cols') { colsAction('toggle', t); return; }
    if (t.getAttribute('data-act') === 'nonempty') { colMenuAction('nonempty', t); return; }
    var v = m.vals[+t.getAttribute('data-v')];
    if (!v) return;
    var sel = currentSel(m.name);
    if (t.checked) sel[v.t] = true; else delete sel[v.t];
    setValues(m.name, sel);
});
document.addEventListener('input', function(e){
    var t = e.target;
    if (!t) return;
    if (t.id === 'rpZoom') { setZoom(+t.value); return; }
    if (t.id === 'rpZoomNum') { if (t.value !== '' && isFinite(+t.value)) setZoom(+t.value, true); return; }
    if (proj.menu && proj.menu.type === 'col' && t.classList && t.classList.contains('rp-search') && proj.menu.el.contains(t)) syncColMenu();
});
document.addEventListener('keydown', function(e){
    var t = e.target;
    if (t && t.id === 'rpZoomNum' && e.key === 'Enter') { e.preventDefault(); setZoom(t.value === '' ? proj.zoom : +t.value); t.blur(); return; }
    if (proj.ed && t === proj.ed.ta) {
        if (e.key === 'Enter' && !e.shiftKey && !e.isComposing) { e.preventDefault(); saveEdits(); return; }
        if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); var td = proj.ed.td; commitEditor(true); td.focus && td.focus(); return; }
        return;
    }
    if (e.key !== 'Escape') return;
    if (proj.menu) { e.preventDefault(); e.stopPropagation(); closePop(true); return; }
    if (tip.el && !tip.el.hidden) hideTip();
}, true);
window.addEventListener('scroll', function(e){
    if (tip.el && !tip.el.hidden && e.target !== tip.el) hideTip();
    if (proj.menu && !(e.target && e.target.nodeType === 1 && proj.menu.el.contains(e.target))) {
        var op = menuOpener(proj.menu), r = op && op.getBoundingClientRect();
        if (!r || r.bottom < 0 || r.top > window.innerHeight) closePop(false); else placePop();
    }
}, true);
window.addEventListener('resize', function(){ hideTip(); if (proj.menu) placePop(); });

/* перетаскивание плашек в окне «Колонки» */
function clearDropMarks(){
    var m = proj.menu;
    if (!m || m.type !== 'cols') return;
    Array.prototype.forEach.call(m.el.querySelectorAll('.rp-ci'), function(li){ li.classList.remove('drop-before', 'drop-after', 'dragging'); });
}
document.addEventListener('dragstart', function(e){
    var li = e.target && e.target.closest && e.target.closest('.rp-pop-cols .rp-ci');
    if (!li) return;
    proj.drag = { from: +li.getAttribute('data-k'), to: null };
    li.classList.add('dragging');
    if (e.dataTransfer) { e.dataTransfer.effectAllowed = 'move'; try { e.dataTransfer.setData('text/plain', li.getAttribute('data-k')); } catch (x) {} }
});
document.addEventListener('dragover', function(e){
    if (!proj.drag) return;
    var li = e.target && e.target.closest && e.target.closest('.rp-pop-cols .rp-ci');
    if (!li) return;
    e.preventDefault();
    if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';
    var r = li.getBoundingClientRect(), after = e.clientY > r.top + r.height / 2;
    clearDropMarks();
    proj.menu.el.querySelector('.rp-ci[data-k="' + proj.drag.from + '"]').classList.add('dragging');
    li.classList.add(after ? 'drop-after' : 'drop-before');
    proj.drag.to = +li.getAttribute('data-k') + (after ? 1 : 0);
});
document.addEventListener('drop', function(e){
    if (!proj.drag) return;
    e.preventDefault();
    var d = proj.drag; proj.drag = null;
    clearDropMarks();
    if (d.to == null) return;
    var to = d.to > d.from ? d.to - 1 : d.to;
    if (moveCol(d.from, to)) colsChanged('input[data-k="' + to + '"]');
});
document.addEventListener('dragend', function(){ if (proj.drag) { proj.drag = null; clearDropMarks(); } });

/* ---- ползунок кварталов: «Итог за год», кварталы текущего и прошлого года, «Ранее» ----
   Текущий год — год последнего квартала с баллами (в листе новые кварталы левее). */
var YEAR_KEY = '\u0001year', EARLIER_KEY = '\u0001earlier';
function qYear(q){ var m = /(?:^|\D)(\d{4})(?!\d)/.exec(String(q)); return m ? +m[1] : null; }
function isNum(v){ return typeof v === 'number' && isFinite(v); }
function hasScores(qi){ return ((st.data && st.data.rows) || []).some(function(r){ return isNum(r.values[qi]); }); }
function sliderModel(){
    var qs = (st.data && st.data.quarters) || [], latest = -1, i;
    for (i = 0; i < qs.length; i++) if (hasScores(i)) { latest = i; break; }
    var year = latest >= 0 ? qYear(qs[latest]) : null;
    var recent = [], earlier = [], yearQs = [];
    qs.forEach(function(q, j){
        var y = qYear(q);
        if (year != null && y != null && y > year) return;  // кварталы новее последнего с баллами (пустые) не показываем
        if (year != null && y != null && y < year - 1) earlier.push(j); else recent.push(j);
        if (year != null && y === year && hasScores(j)) yearQs.push(j);
    });
    var stops = [];
    if (yearQs.length) stops.push({ key: YEAR_KEY, label: 'Итог ' + year, edge: true });
    recent.forEach(function(j){ stops.push({ key: qs[j], label: qs[j] }); });
    if (earlier.length) stops.push({ key: EARLIER_KEY, label: 'Ранее', edge: true });
    return { qs: qs, latest: latest, year: year, yearQs: yearQs, earlier: earlier, stops: stops };
}
function stopIndex(m){
    for (var i = 0; i < m.stops.length; i++) if (m.stops[i].key === st.sel) return i;
    return 0;
}
function applySel(m){  // st.quarter — квартал, баллы которого рисует график ('' — «Итог за год»)
    if (!m.stops.some(function(s){ return s.key === st.sel; }))  // по умолчанию — последний квартал с баллами
        st.sel = m.latest >= 0 ? m.qs[m.latest] : (m.stops[0] ? m.stops[0].key : '');
    if (st.sel === EARLIER_KEY) {
        var names = m.earlier.map(function(j){ return m.qs[j]; });
        if (names.indexOf(st.earlierQ) < 0) st.earlierQ = names[0];
        st.quarter = st.earlierQ;
    } else st.quarter = st.sel === YEAR_KEY ? '' : st.sel;
}
function quarterSlider(m){
    var n = m.stops.length;
    var html = '<div class="rq-title" id="ratingQTitle">Квартал</div>' +
        '<div class="rq" id="ratingQuarter" role="slider" tabindex="0" aria-labelledby="ratingQTitle" aria-orientation="vertical"' +
        ' aria-valuemin="0" aria-valuemax="' + (n - 1) + '" style="min-height:' + Math.max(200, n * 24) + 'px">' +
        '<div class="rq-area"><div class="rq-rail"></div>' +
        m.stops.map(function(s, i){
            return '<span class="rq-stop' + (s.edge ? ' rq-edge' : '') + '" data-i="' + i + '" style="top:' + (n > 1 ? i / (n - 1) * 100 : 50) + '%">' +
                '<span class="rq-lab">' + esc(s.label) + '</span><i></i></span>';
        }).join('') + '<span class="rq-thumb"></span></div></div>';
    if (m.earlier.length) html += '<div class="rq-earlier" id="ratingEarlierWrap" hidden>' +
        '<select class="rq-select" id="ratingEarlier" aria-label="Квартал раньше ' + esc(m.year - 1) + ' года" title="Квартал раньше ' + esc(m.year - 1) + ' года">' +
        m.earlier.map(function(j){ return '<option value="' + esc(m.qs[j]) + '">' + esc(m.qs[j]) + '</option>'; }).join('') +
        '</select></div>';
    return html;
}
function stopText(m){
    if (st.sel === YEAR_KEY) return 'Итог ' + m.year;
    if (st.sel === EARLIER_KEY) return 'Ранее: ' + st.earlierQ;
    return st.sel;
}
function syncSlider(){
    var s = byId('ratingQuarter'), m = st.model;
    if (!s || !m || !m.stops.length) return;
    var n = m.stops.length, si = stopIndex(m);
    s.setAttribute('aria-valuenow', String(n - 1 - si));  // вверх = более новый квартал
    s.setAttribute('aria-valuetext', stopText(m));
    var th = s.querySelector('.rq-thumb');
    if (th) { th.style.top = (n > 1 ? si / (n - 1) * 100 : 50) + '%'; th.classList.toggle('rq-edge', !!m.stops[si].edge); }
    Array.prototype.forEach.call(s.querySelectorAll('.rq-stop'), function(el){
        el.classList.toggle('on', +el.getAttribute('data-i') === si);
    });
    var w = byId('ratingEarlierWrap'), sel = byId('ratingEarlier');
    if (w) w.hidden = st.sel !== EARLIER_KEY;
    if (sel && st.earlierQ && sel.value !== st.earlierQ) sel.value = st.earlierQ;
}
function setStop(i){
    var m = st.model;
    if (!m || !m.stops.length) return;
    i = Math.max(0, Math.min(m.stops.length - 1, i));
    if (m.stops[i].key === st.sel) return;
    st.sel = m.stops[i].key;
    applySel(m); syncSlider(); renderBars();
}
function pickEarlier(q){
    var m = st.model;
    if (!m) return;
    st.earlierQ = q; st.sel = EARLIER_KEY;
    applySel(m); syncSlider(); renderBars();
}
function quarterAt(s, y){
    var n = st.model ? st.model.stops.length : 0, a = s.querySelector('.rq-area').getBoundingClientRect();
    if (n < 2 || !a.height) return 0;
    return Math.round(Math.max(0, Math.min(1, (y - a.top) / a.height)) * (n - 1));
}
document.addEventListener('pointerdown', function(e){
    var s = e.target && e.target.closest && e.target.closest('#ratingQuarter');
    if (!s || (e.pointerType === 'mouse' && e.button !== 0)) return;
    e.preventDefault();
    s.focus({ preventScroll: true });
    st.qdrag = e.pointerId;
    try { s.setPointerCapture(e.pointerId); } catch (x) {}
    setStop(quarterAt(s, e.clientY));
});
document.addEventListener('pointermove', function(e){
    if (st.qdrag == null || e.pointerId !== st.qdrag) return;
    var s = byId('ratingQuarter');
    if (s) setStop(quarterAt(s, e.clientY));
});
['pointerup', 'pointercancel'].forEach(function(type){
    document.addEventListener(type, function(e){ if (e.pointerId === st.qdrag) st.qdrag = null; });
});
document.addEventListener('keydown', function(e){
    if (!e.target || e.target.id !== 'ratingQuarter' || !st.model) return;
    var si = stopIndex(st.model), to = null;
    if (e.key === 'ArrowUp' || e.key === 'ArrowLeft' || e.key === 'PageUp') to = si - 1;
    else if (e.key === 'ArrowDown' || e.key === 'ArrowRight' || e.key === 'PageDown') to = si + 1;
    else if (e.key === 'Home') to = 0;
    else if (e.key === 'End') to = st.model.stops.length - 1;
    if (to == null) return;
    e.preventDefault();
    setStop(to);
});

function renderChart(){
    var box = byId('ratingChart');
    if (!box) return;
    var d = st.data, qs = (d && d.quarters) || [], msg = '';
    if (!d) msg = '<div class="rt-empty">Загрузка…</div>';
    else if (d.file_error) msg = '<div class="rt-empty rt-error">' + esc(d.file_error) + '</div>';
    else if (!qs.length) msg = '<div class="rt-empty">В таблице нет кварталов</div>';
    if (msg) { box.innerHTML = msg; st.qsKey = ''; st.model = null; return; }
    var m = sliderModel();
    st.model = m;
    applySel(m);
    var key = m.stops.map(function(s){ return s.key; }).join('\u0002') + '\u0003' + m.earlier.map(function(j){ return qs[j]; }).join('\u0002');
    if (st.qsKey !== key || !byId('ratingQuarter') || !byId('ratingBars')) {
        box.innerHTML = '<div class="rt-qchart"><div class="rq-wrap">' + quarterSlider(m) + '</div>' +
            '<div class="rt-bars" id="ratingBars"></div></div>';
        st.qsKey = key;
    }
    syncSlider();
    renderBars();
}
function quarterRanks(qi){
    var rows = ((st.data && st.data.rows) || []).map(function(r){ return { bank: r.bank, v: r.values[qi] }; })
        .filter(function(r){ return isNum(r.v); })
        .sort(function(a, b){ return b.v - a.v || a.bank.localeCompare(b.bank, 'ru'); });
    // место: одинаковые баллы (до 3 знаков) — всем среднее арифметическое занятых позиций (2-я и 3-я -> 2,5);
    // pos — первая позиция группы: по ней подсвечиваются первые пять
    for (var i = 0; i < rows.length;) {
        var j = i, k = Math.round(rows[i].v * 1000);
        while (j + 1 < rows.length && Math.round(rows[j + 1].v * 1000) === k) j++;
        for (var n = i; n <= j; n++) { rows[n].rank = (i + j) / 2 + 1; rows[n].pos = i + 1; }
        i = j + 1;
    }
    return rows;
}
/* «Итог за год»: сумма мест банка за кварталы года, где есть баллы; меньше сумма — выше место.
   Одинаковая сумма — всем среднее арифметическое занятых позиций (2-я и 3-я -> 2,5). */
function yearRows(m){
    var by = dict(), rows = [];
    m.yearQs.forEach(function(qi){
        quarterRanks(qi).forEach(function(r){
            var b = by[r.bank];
            if (!b) { b = by[r.bank] = { bank: r.bank, v: 0, n: 0, parts: dict() }; rows.push(b); }
            b.v += r.rank; b.n++; b.parts[qi] = r.rank;
        });
    });
    rows.sort(function(a, b){ return a.v - b.v || a.bank.localeCompare(b.bank, 'ru'); });
    for (var i = 0; i < rows.length;) {
        var j = i;
        while (j + 1 < rows.length && rows[j + 1].v === rows[i].v) j++;
        for (var k = i; k <= j; k++) { rows[k].rank = (i + j) / 2 + 1; rows[k].pos = i + 1; }
        i = j + 1;
    }
    return rows;
}
var SEG_MIN = 28;  // «Итог года»: ширина части столбца не меньше 28 px — место «1» не сжимается
function fmtPlace(p){ return String(p).replace('.', ','); }
function renderBars(){
    var box = byId('ratingBars'), d = st.data, m = st.model;
    if (!box || !d || !m) return;
    var yearMode = st.sel === YEAR_KEY, nq = m.yearQs.length;
    var rows = yearMode ? yearRows(m) : quarterRanks((d.quarters || []).indexOf(st.quarter));
    var max = 0;
    rows.forEach(function(r){ if (r.v > max) max = r.v; });
    var step = niceStep(max), top = Math.max(step, Math.ceil(max / step) * step);
    var ticks = []; for (var t = 0; t <= top + step / 1e6; t += step) ticks.push(t);
    var grid = ticks.slice(1).map(function(t){ return '<div class="rt-grid" style="left:' + (t / top * 100) + '%"></div>'; }).join('');
    var html = '', qOrder = m.yearQs.slice().reverse();  // кварталы года слева направо: от раннего к позднему
    html += '<div class="rt-chart' + (yearMode ? ' rt-year' : '') + '">';
    html += '<div class="rt-ylabel">Банк</div><div></div>';
    if (!rows.length) html += '<div></div><div class="rt-empty">' + (yearMode ? 'Нет баллов за ' + esc(m.year) + ' год' : 'Нет баллов за выбранный квартал') + '</div>';
    if (yearMode) rows.forEach(function(r){
        var w = Math.max(0, r.v) / top * 100, place = fmtPlace(r.rank), minW = r.n * SEG_MIN;
        var segs = qOrder.map(function(qi, qn){
            var p = r.parts[qi];
            if (p == null) return '';
            return '<div class="ry-seg ry-q' + qn + '" style="flex:' + p + ' 1 0px" title="' + esc(m.qs[qi] + ': ' + fmtPlace(p) + ' место') + '">' + esc(fmtPlace(p)) + '</div>';
        }).join('');
        var tipText = place + ' место · ' + r.bank + ': сумма мест ' + fmtPlace(r.v) + (r.n < nq ? ' (учтено кварталов: ' + r.n + ' из ' + nq + ')' : '');
        html += '<div class="rt-bank">' + esc(r.bank) + '<span class="rt-rank rt-rank-in' + (place.length > 2 ? ' rt-rank-w' : '') + (r.pos <= 5 ? ' rt-rank-top' : '') + '" title="' + esc(place + ' место за год') + '">' + esc(place) + '</span></div>' +
            '<div class="rt-track">' + grid + '<div class="rt-bar ry-bar' + (r.pos <= 5 ? ' rt-top' : '') + '" style="width:' + w + '%;min-width:' + minW + 'px" title="' + esc(tipText) + '">' + segs + '</div>' +
            '<span class="ry-sum" style="left:max(' + minW + 'px, ' + w + '%)" title="' + esc(tipText) + '">' + esc(fmtPlace(r.v)) + '</span></div>';
    });
    else rows.forEach(function(r){
        var w = Math.max(0, r.v) / top * 100, place = fmtPlace(r.rank), wide = place.length > 2;
        var tipText = yearMode
            ? place + ' место · ' + r.bank + ': сумма мест ' + r.v + (r.n < nq ? ' (учтено кварталов: ' + r.n + ' из ' + nq + ')' : '')
            : place + ' место · ' + r.bank + ': ' + fmt(r.v);
        html += '<div class="rt-bank">' + esc(r.bank) + '</div>' +
            '<div class="rt-track">' + grid + '<div class="rt-bar' + (r.pos <= 5 ? ' rt-top' : '') + '" style="width:' + w + '%" title="' + esc(tipText) + '">' +
            '<span class="rt-rank' + (wide ? ' rt-rank-w' : '') + '">' + esc(place) + '</span></div>' +
            '<span class="rt-val" style="left:max(' + (wide ? 34 : 24) + 'px, ' + w + '%)">' + (yearMode ? esc(String(r.v)) : fmt(r.v)) + '</span></div>';
    });
    html += '<div></div><div class="rt-axis">' + ticks.map(function(t){
        return '<span class="rt-tick" style="left:' + (t / top * 100) + '%">' + esc(String(+t.toFixed(6)).replace('.', ',')) + '</span>';
    }).join('') + '</div>';
    html += '<div></div><div class="rt-axis-label">' + (yearMode ? 'Сумма рангов' : 'Количество баллов') + '</div>';
    if (yearMode && rows.length) html += '<div></div><div class="rl-legend ry-legend">' + qOrder.map(function(qi, qn){
        return '<span><i class="ry-q' + qn + '"></i>' + esc(m.qs[qi]) + '</span>';
    }).join('') + '</div>';
    html += '</div>';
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

var ICON_PENCIL = '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L7 19l-4 1 1-4z"/></svg>';
var ICON_UPLOAD = '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false"><path d="M12 15V4"/><path d="M7 9l5-5 5 5"/><path d="M5 15v3a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2v-3"/></svg>';
var ICON_REFRESH = '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false"><path d="M21 12a9 9 0 1 1-2.64-6.36L21 8"/><path d="M21 3v5h-5"/></svg>';
function renderMeta(){
    var m = byId('ratingMeta');
    if (m) m.textContent = st.data && st.data.updated_at ? 'Последнее обновление: ' + st.data.updated_at : '';
    var tools = byId('ratingTools');
    if (!tools) return;
    if (!byId('ratingRefresh')) {  // справа в шапке: квадратные кнопки-значки, подпись — в title/aria-label
        tools.innerHTML = '<button type="button" class="rt-ibtn" id="ratingUploadOpen" hidden aria-label="Загрузить файл таблицы">' + ICON_UPLOAD + '</button>' +
            '<button type="button" class="rt-ibtn" id="ratingRefresh" aria-label="Обновить данные из файла" title="Обновить: перечитать файл таблицы, графики и таблицу">' + ICON_REFRESH + '</button>';
    }
    var up = byId('ratingUploadOpen'), d = st.data;
    if (!up) return;
    up.hidden = !(d && d.can_edit_path);  // загрузка — только admin
    up.title = 'Загрузить файл .xlsx с компьютера' + (d && d.resolved_path ? '\nСейчас читается: ' + d.resolved_path : '');
}

function applyData(d, force){
    var changed = force || !st.data || d.version !== st.version || d.file_error !== st.data.file_error;
    st.data = d; st.version = d.version || '';
    if (changed) { renderChart(); renderLoad(); renderProjects(); }
    renderMeta();
    syncEditUi();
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
            applyData(d, force);
        })
        .catch(function(e){
            if (!st.data) { st.data = { file_error: e.message || 'Ошибка загрузки', quarters: [], rows: [] }; renderChart(); renderLoad(); renderProjects(); }
        })
        .then(function(){ st.busy = false; if (st.again) { st.again = false; load(true); } });
}
/* кнопка «Обновить»: перечитать файл на сервере мимо кеша и перерисовать всё */
function refreshNow(){
    if (st.refreshing) return;
    st.refreshing = true;
    var b = byId('ratingRefresh');
    if (b) { b.disabled = true; b.classList.add('busy'); b.setAttribute('aria-busy', 'true'); }
    fetch('/api/plugins/rating/data?refresh=1', { credentials: 'same-origin', cache: 'no-store' })
        .then(function(r){ return r.json(); })
        .then(function(d){
            if (!d || !d.success) throw new Error((d && d.error) || 'Ошибка загрузки');
            applyData(d, true);
            if (window.trkNotify) window.trkNotify(d.file_error ? '❌ ' + d.file_error : '✅ Данные перечитаны из файла (изменён ' + (d.updated_at || '—') + ')', d.file_error ? 'error' : 'success');
        })
        .catch(function(e){ if (window.trkNotify) window.trkNotify('❌ ' + (e.message || e), 'error'); })
        .then(function(){
            st.refreshing = false;
            var b2 = byId('ratingRefresh');
            if (b2) { b2.disabled = false; b2.classList.remove('busy'); b2.removeAttribute('aria-busy'); }
        });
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
    if (e.target.closest('.tracker-tab[data-tab]')) { closePop(false); hideTip(); }
    if (e.target.closest('#ratingRefresh')) { refreshNow(); return; }
    if (e.target.closest('#ratingUploadOpen')) { openUpload(); return; }
    if (e.target.closest('#ratingUploadClose') || (e.target.id === 'ratingUploadModal')) { closeUpload(); return; }
    if (e.target.closest('#rpCollapse')) { toggleCollapse(); return; }
});
document.addEventListener('change', function(e){
    if (e.target && e.target.id === 'ratingEarlier') { pickEarlier(e.target.value); return; }
    if (e.target && e.target.id === 'ratingFileInput' && e.target.files && e.target.files[0]) uploadFile(e.target.files[0]);
});
document.addEventListener('visibilitychange', function(){ if (document.visibilityState === 'visible' && isActive()) load(false); });

function boot(){ if (isActive()) activate(); }
if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot); else boot();
})();
"""
