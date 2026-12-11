"""Синхронизация «Карты проверок» трекера с листом «Карта проверок» книги banks_by_season.xlsx.

Два шага, как у загрузки рейтинга:
  inspect(raw, db)          -> план: что будет создано / дополнено, предупреждения. БД не меняется.
  apply(raw, db, user, ...) -> выполняет тот же план в одной транзакции.

Правила (подробно — core/SPEC.md, раздел «Карта проверок: загрузка из таблицы»):
  * Строка файла сопоставляется с задачей трекера по ключу map_key (сохраняется при прошлой загрузке),
    затем по «Наименование АП» + карман, затем по уникальному «Наименование АП». Сравнение без учёта
    регистра, ё/е, лишних пробелов, кавычек и конечной точки. Совпавшая задача не дублируется.
  * Поля трекера (направление, карман, куратор ЦА, руководитель, тип) заполняются из файла, только если
    в трекере они пустые. Непустые значения трекера не перезаписываются: расхождения показываются в плане.
  * Участники объединяются: банки из файла добавляются, имеющиеся не удаляются.
  * Поля самой карты (№, тип активности, статус АП, план. завершение, баллы, исходный текст ТБ)
    хранятся в колонках map_* и при каждой загрузке берутся из файла.
  * Статус трекера ставится из файла только у новых задач.
"""
import io
import json
import re
import secrets
from datetime import datetime

SHEET = 'Карта проверок'
BANKS = ['ББ', 'ВВБ', 'ДВБ', 'МБ', 'ПБ', 'СЗБ', 'СИБ', 'СРБ', 'УБ', 'ЦЧБ', 'ЮЗБ']
# Аббревиатура ТБ -> начало названия банка в справочнике (без учёта регистра)
BANK_NAMES = {'ББ': 'байкальск', 'ВВБ': 'волго-вятск', 'ДВБ': 'дальневосточн', 'МБ': 'московск',
              'ПБ': 'поволжск', 'СЗБ': 'северо-западн', 'СИБ': 'сибирск', 'СРБ': 'среднерусск',
              'УБ': 'уральск', 'ЦЧБ': 'центрально-черноземн', 'ЮЗБ': 'юго-западн'}
MAP_COLS = (('map_no', "TEXT DEFAULT ''"), ('map_key', "TEXT DEFAULT ''"), ('map_activity', "TEXT DEFAULT ''"),
            ('map_status', "TEXT DEFAULT ''"), ('map_lead_tb', "TEXT DEFAULT ''"),
            ('map_participants', "TEXT DEFAULT ''"), ('map_plan_end', "TEXT DEFAULT ''"),
            ('map_scores_json', "TEXT DEFAULT ''"), ('map_synced_at', "TEXT DEFAULT ''"))
# Заголовок -> поле. Ищется по началу нормализованного заголовка.
HEADERS = (('номер', 'no'), ('направление', 'direction'), ('тип активности', 'activity'), ('карман', 'pocket'),
           ('ответственный', 'responsible'), ('наименование ап', 'name'), ('статус ап', 'status'),
           ('отв. тб', 'lead'), ('отв тб', 'lead'), ('участники', 'participants'),
           ('дата планируемого завершения', 'plan_end'), ('дата', 'plan_end'))
STATUS_DONE = ('завершено', 'завершена', 'завершен')
STATUS_CANCEL = ('отмена', 'отменено', 'отменена')
MAX_ROWS = 5000


def _norm(v):
    return re.sub(r'\s+', ' ', str(v if v is not None else '')).strip().lower().replace('ё', 'е')


def norm_name(v):
    s = _norm(v)
    s = re.sub(r'[«»"“”„\']', '', s)
    s = re.sub(r'\s+', ' ', s).strip().rstrip('.').strip()
    return s


def _txt(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, datetime):
        return v.strftime('%d.%m.%Y')
    return re.sub(r'[ \t]+', ' ', str(v)).strip()


def _num(v):
    if v is None or v == '':
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace('\xa0', '').replace(' ', '').replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return None


def ensure_columns(db):
    cols = {r['name'] for r in db.query('PRAGMA table_info(tasks)')}
    # audit_type обычно добавляет миграция app.py; здесь — на случай старой БД
    for c, ddl in MAP_COLS + (('audit_type', "TEXT DEFAULT ''"),):
        if c not in cols:
            db.exec('ALTER TABLE tasks ADD COLUMN %s %s' % (c, ddl))
            print('[INIT] tasks.%s добавлено' % c)


def split_banks(text):
    """«ПБ, ЦЧБ / ВВБ. СЗБ и УБ» -> ['ПБ','ЦЧБ','ВВБ','СЗБ','УБ'] (только известные аббревиатуры) и остаток."""
    known, rest = [], []
    for p in re.split(r'[,;/.\n]+|\s+и\s+', str(text or '')):
        p = p.strip().upper()
        if not p:
            continue
        if p in BANKS:
            if p not in known:
                known.append(p)
        else:
            rest.append(p)
    return known, rest


# ---------------- чтение файла ----------------
def read_rows(raw):
    """bytes xlsx -> (rows: list[dict], warnings). ValueError — если лист/шапка не найдены."""
    import openpyxl
    try:
        wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception as e:
        raise ValueError('Не удалось открыть файл как .xlsx (%s)' % type(e).__name__)
    try:
        ws = None
        for sn in wb.sheetnames:
            if _norm(sn) == _norm(SHEET):
                ws = wb[sn]
                break
        if ws is None:
            raise ValueError('В файле нет листа «%s»' % SHEET)
        it = ws.iter_rows(values_only=True)
        head, hidx = None, 0
        for i, r in enumerate(it):
            if i > 15:
                break
            if any(_norm(c).startswith('наименование ап') for c in (r or ())):
                head, hidx = list(r), i
                break
        if head is None:
            raise ValueError('На листе «%s» не найдена шапка со столбцом «Наименование АП»' % SHEET)
        cmap, banks = {}, {}
        for j, c in enumerate(head):
            h = _norm(c)
            if not h:
                continue
            up = str(c).strip().upper()
            if up in BANKS:
                banks[up] = j
                continue
            for pref, key in HEADERS:
                if h.startswith(pref) and key not in cmap:
                    cmap[key] = j
                    break
        rows, warns = [], []
        for n, r in enumerate(it, start=hidx + 2):
            r = list(r or ())
            g = lambda k: r[cmap[k]] if k in cmap and cmap[k] < len(r) else None
            name = _txt(g('name'))
            if not name:
                if any(_txt(x) for x in r):
                    warns.append('Строка %d: нет «Наименование АП», пропущена' % n)
                continue
            if len(rows) >= MAX_ROWS:
                raise ValueError('Слишком много строк (больше %d)' % MAX_ROWS)
            scores = {}
            for b, j in banks.items():
                v = r[j] if j < len(r) else None
                x = _num(v)
                if x is None and _txt(v):
                    warns.append('Строка %d, %s: «%s» не число, балл не учтён' % (n, b, _txt(v)))
                if x:
                    scores[b] = x
            rows.append({'row': n, 'no': _txt(g('no')), 'direction': _txt(g('direction')),
                         'activity': _txt(g('activity')), 'pocket': _txt(g('pocket')),
                         'responsible': _txt(g('responsible')), 'name': name[:200],
                         'status': _txt(g('status')), 'lead': _txt(g('lead')),
                         'participants': _txt(g('participants')), 'plan_end': _txt(g('plan_end')),
                         'scores': scores})
        if not rows:
            raise ValueError('На листе «%s» нет строк с проверками' % SHEET)
        return rows, warns
    finally:
        wb.close()


# ---------------- план ----------------
def _direction(v):
    s = _norm(v)
    if s.startswith('к'):
        return 'корпоративная'
    if s.startswith('р'):
        return 'розничная'
    return ''


def _pocket(v):
    s = _txt(v)
    return '' if _norm(s) in ('вне кармана', '-', '—', '') else s[:200]


def _status(v):
    s = _norm(v)
    if s in STATUS_DONE:
        return 'done'
    if s in STATUS_CANCEL:
        return 'cancelled'
    return 'active'


def _bank_ids(db):
    out = {}
    for d in db.query('SELECT id, name FROM departments'):
        nm = _norm(d.get('name'))
        for ab, pref in BANK_NAMES.items():
            if nm.startswith(pref) and ab not in out:
                out[ab] = d['id']
    return out


def map_key(name, pocket):
    return norm_name(name) + '|' + norm_name(_pocket(pocket))


def build_plan(db, rows):
    ensure_columns(db)
    tasks = db.query('SELECT * FROM tasks')
    tdeps = {}
    for r in db.query('SELECT task_id, department_id FROM task_departments'):
        tdeps.setdefault(r['task_id'], set()).add(r['department_id'])
    bank_id = _bank_ids(db)
    by_key, by_name_pocket, by_name = {}, {}, {}
    for t in tasks:
        if t.get('map_key'):
            by_key.setdefault(t['map_key'], []).append(t)
        nn = norm_name(t.get('name'))
        by_name_pocket.setdefault((nn, norm_name(t.get('pocket'))), []).append(t)
        by_name.setdefault(nn, []).append(t)
    file_names = {}
    for r in rows:
        file_names[norm_name(r['name'])] = file_names.get(norm_name(r['name']), 0) + 1
    used, items, warns, missing_banks = set(), [], [], set()
    seen_keys = {}
    for r in rows:
        key = map_key(r['name'], r['pocket'])
        if key in seen_keys:
            warns.append('Строка %d повторяет строку %d (то же наименование и карман), пропущена'
                         % (r['row'], seen_keys[key]))
            continue
        seen_keys[key] = r['row']
        nn = norm_name(r['name'])
        cand = [t for t in by_key.get(key, []) if t['id'] not in used]
        how = 'ключ прошлой загрузки'
        if not cand:
            cand = [t for t in by_name_pocket.get((nn, norm_name(_pocket(r['pocket']))), []) if t['id'] not in used]
            how = 'наименование и карман'
        if not cand and file_names.get(nn) == 1:
            c2 = [t for t in by_name.get(nn, []) if t['id'] not in used and not t.get('map_key')]
            if len(c2) == 1:
                cand, how = c2, 'наименование'
            elif len(c2) > 1:
                warns.append('Строка %d «%s»: в трекере %d задачи с таким наименованием, создана новая'
                             % (r['row'], r['name'], len(c2)))
        task = cand[0] if cand else None
        if len(cand) > 1:
            warns.append('Строка %d «%s»: подходит %d задач трекера, взята первая' % (r['row'], r['name'], len(cand)))
        lead_ab, lead_rest = split_banks(r['lead'])
        part_ab, part_rest = split_banks(r['participants'])
        for ab in lead_ab + part_ab:
            if ab not in bank_id:
                missing_banks.add(ab)
        for x in lead_rest + part_rest:
            warns.append('Строка %d: «%s» не распознан как ТБ, остался только текстом' % (r['row'], x))
        lead_id = bank_id.get(lead_ab[0]) if lead_ab else ''
        dep_ids = [bank_id[a] for a in ([lead_ab[0]] if lead_ab else []) + part_ab if a in bank_id]
        audit_type = 'АП' if _norm(r['activity']) in ('ап', 'аудиторская проверка') else ('Другое' if r['activity'] else '')
        want = {'task_type': _direction(r['direction']), 'pocket': _pocket(r['pocket']),
                'curator': r['responsible'][:100], 'lead_department': lead_id or '', 'audit_type': audit_type}
        mp = {'map_no': r['no'][:20], 'map_key': key, 'map_activity': r['activity'][:200],
              'map_status': r['status'][:100], 'map_lead_tb': r['lead'][:200],
              'map_participants': r['participants'][:500], 'map_plan_end': r['plan_end'][:50],
              'map_scores_json': json.dumps(r['scores'], ensure_ascii=False) if r['scores'] else ''}
        it = {'row': r['row'], 'name': r['name'], 'map': mp}
        if task is None:
            it.update(action='create', fields=dict(want, status=_status(r['status'])), add_deps=sorted(set(dep_ids)))
        else:
            used.add(task['id'])
            fill, conflicts = {}, []
            for f, v in want.items():
                cur = str(task.get(f) or '').strip()
                if not v:
                    continue
                if not cur or (f == 'curator' and cur == 'нет'):
                    fill[f] = v
                elif cur != v:
                    conflicts.append({'field': f, 'tracker': cur, 'file': v})
            have = tdeps.get(task['id'], set())
            add = sorted(set(dep_ids) - have)
            map_changed = any(str(task.get(k) or '') != str(v) for k, v in mp.items())
            it.update(action='update' if (fill or add or map_changed) else 'same', task_id=task['id'],
                      match=how, fields=fill, add_deps=add, conflicts=conflicts)
        items.append(it)
    if missing_banks:
        warns.append('Нет в справочнике банков: %s. Они остались только текстом в «Отв. ТБ»/«Участники»'
                     % ', '.join(sorted(missing_banks)))
    summary = {k: sum(1 for i in items if i['action'] == k) for k in ('create', 'update', 'same')}
    summary['conflicts'] = sum(len(i.get('conflicts') or []) for i in items)
    summary['rows'] = len(rows)
    return {'items': items, 'warnings': warns, 'summary': summary}


def apply_plan(db, plan, now=None):
    """Выполняет план в одной транзакции. Возвращает {created: [ids], updated: [ids]}."""
    now = now or datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    created, updated = [], []
    with db.transaction() as tx:
        for it in plan['items']:
            mp = dict(it['map'], map_synced_at=now)
            if it['action'] == 'create':
                tid = 'map_' + secrets.token_hex(5)
                f = it['fields']
                cols = ['id', 'name', 'icon', 'status', 'task_type', 'pocket', 'curator', 'task_kind',
                        'lead_department', 'audit_type', 'created_at'] + list(mp)
                vals = [tid, it['name'], '📋', f['status'], f['task_type'], f['pocket'], f['curator'], 'audit',
                        f['lead_department'], f['audit_type'], now] + list(mp.values())
                tx.exec('INSERT INTO tasks (%s) VALUES (%s)' % (','.join(cols), ','.join('?' * len(cols))), vals)
                created.append(tid)
            elif it['action'] == 'update':
                tid = it['task_id']
                sets = dict(it['fields'], **mp)
                tx.exec('UPDATE tasks SET %s WHERE id=?' % ', '.join('%s=?' % k for k in sets),
                        list(sets.values()) + [tid])
                updated.append(tid)
            else:
                continue
            for d in it['add_deps']:
                tx.exec('INSERT OR IGNORE INTO task_departments (task_id, department_id, share) VALUES (?,?,100)',
                        (tid, d))
    return {'created': created, 'updated': updated}
