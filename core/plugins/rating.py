# -*- coding: utf-8 -*-
"""plugins/rating.py — вкладка «🏆 Рейтинг»: баллы банков из Excel-таблицы.

Источник — лист «Рейтинг QlikSense» XLSX-файла. Первая строка: A1 — «Банк»,
дальше названия кварталов («Осень 2026» …); ниже — банк и баллы по кварталам.
Путь к файлу хранится в settings (ключ rating.xlsx_path), меняет его только
администратор. Относительный путь считается от каталога core/.
Файл перечитывается при изменении mtime/size; frontend опрашивает API,
пока вкладка открыта. Разметка вкладки — в tracker.html.
"""
__version__ = '1.0'
__description__ = 'Рейтинг: гистограмма баллов банков по кварталам из XLSX (лист «Рейтинг QlikSense»)'

import io
import json
import threading
from datetime import datetime
from pathlib import Path

from flask import request, jsonify

SHEET_NAME = 'Рейтинг QlikSense'
SETTING_KEY = 'rating.xlsx_path'
DEFAULT_PATH = '../../tables/banks_by_season.xlsx'
CORE_DIR = Path(__file__).resolve().parent.parent
ALLOWED_EXT = ('.xlsx', '.xlsm')
MAX_PATH_LEN = 1024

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


def _parse(raw):
    """XLSX bytes -> {'quarters': [...], 'rows': [{'bank', 'values'}]}."""
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    try:
        if SHEET_NAME not in wb.sheetnames:
            raise ValueError('В файле нет листа «' + SHEET_NAME + '»')
        it = wb[SHEET_NAME].iter_rows(values_only=True)
        header = next(it, None)
        if not header:
            raise ValueError('Лист «' + SHEET_NAME + '» пустой')
        cols = []  # (индекс колонки, название квартала)
        for i, h in enumerate(header):
            if i == 0:
                continue
            name = str(h).strip() if h is not None else ''
            if name:
                cols.append((i, name))
        if not cols:
            raise ValueError('В первой строке листа нет названий кварталов')
        rows = []
        for r in it:
            if not r:
                continue
            bank = str(r[0]).strip() if r[0] is not None else ''
            if not bank:
                continue
            rows.append({'bank': bank,
                         'values': [_num(r[i]) if i < len(r) else None for i, _ in cols]})
        return {'quarters': [n for _, n in cols], 'rows': rows}
    finally:
        wb.close()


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
    try:
        data = _parse(raw)
    except ValueError:
        raise
    except Exception:
        raise ValueError('Файл не удалось разобрать как XLSX')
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
            out.update(quarters=data['quarters'], rows=data['rows'],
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
        try:
            db.exec('INSERT INTO audit_log (ts, user_id, username, kind, entity, entity_id, details) VALUES (?,?,?,?,?,?,?)',
                    (datetime.now().strftime('%Y-%m-%d %H:%M:%S'), u.get('id'), u.get('username', ''),
                     'update', 'rating_path', SETTING_KEY,
                     json.dumps({'old': old, 'new': path_str}, ensure_ascii=False)))
        except Exception as _e:
            print('[rating] audit: ' + str(_e))
        return jsonify({'success': True, 'path': path_str, 'resolved_path': str(resolved),
                        'quarters': len(data['quarters']), 'banks': len(data['rows'])})


_JS = r"""
(function(){
'use strict';
if (window.__trkRatingV1) return;
window.__trkRatingV1 = true;

var POLL_MS = 30000;
var st = { data: null, quarter: '', version: '', timer: null, busy: false };

function byId(id){ return document.getElementById(id); }
function esc(s){ return String(s == null ? '' : s).replace(/[&<>"']/g, function(c){
    return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
function fmt(v){ return v.toLocaleString('ru-RU', {minimumFractionDigits: 3, maximumFractionDigits: 3}); }
function panel(){ return byId('panel-rating'); }
function isActive(){ var p = panel(); return !!(p && p.classList.contains('active')); }

(function injectCss(){
    if (byId('trkRatingCss')) return;
    var s = document.createElement('style');
    s.id = 'trkRatingCss';
    s.textContent = [
      '#panel-rating .rt-wrap{max-width:1100px;margin:0 auto;padding:4px 0 24px}',
      '#panel-rating .rt-head{display:flex;align-items:baseline;gap:14px;flex-wrap:wrap;margin-bottom:14px}',
      '#panel-rating .rt-title{font-size:1.25rem;font-weight:700;color:var(--trk-text)}',
      '#panel-rating .rt-meta{font-size:12px;color:var(--trk-meta)}',
      '#panel-rating .rt-card{background:var(--trk-card-bg);border:1px solid var(--trk-card-border);border-radius:var(--trk-radius,16px);padding:18px 22px}',
      '#panel-rating .rt-chart{display:grid;grid-template-columns:max-content 1fr;column-gap:12px;row-gap:6px;align-items:center}',
      '#panel-rating .rt-bank{font-weight:600;color:var(--trk-text);text-align:right;white-space:nowrap;font-size:13px}',
      '#panel-rating .rt-track{position:relative;height:24px;border-left:1px solid var(--trk-meta)}',
      '#panel-rating .rt-grid{position:absolute;top:-3px;bottom:-3px;width:0;border-left:1px dashed var(--trk-card-border)}',
      '#panel-rating .rt-bar{position:relative;height:100%;background:#2e9e4f;border-radius:0 4px 4px 0;min-width:2px}',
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
      '#panel-rating .rt-admin-hint{flex-basis:100%;font-size:12px;color:var(--trk-meta);word-break:break-all}'
    ].join('\n');
    document.head.appendChild(s);
})();

function niceStep(max){
    if (!(max > 0)) return 1;
    var raw = max / 5, p = Math.pow(10, Math.floor(Math.log10(raw))), n = raw / p;
    return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * p;
}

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
            '<div class="rt-track">' + grid + '<div class="rt-bar" style="width:' + w + '%" title="' + esc(r.bank + ': ' + fmt(r.v)) + '"></div>' +
            '<span class="rt-val" style="left:' + w + '%">' + fmt(r.v) + '</span></div>';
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
            '<div class="rt-admin-hint" id="ratingPathHint"></div>';
        inp = byId('ratingPathInput');
        inp.value = d.path || '';
    } else if (document.activeElement !== inp && !inp.dataset.dirty) {
        inp.value = d.path || '';
    }
    var h = byId('ratingPathHint');
    if (h) h.textContent = 'Лист «Рейтинг QlikSense». Относительный путь считается от папки core. Сейчас читается: ' + (d.resolved_path || '—');
}

function load(force){
    if (st.busy) return;
    st.busy = true;
    fetch('/api/plugins/rating/data', { credentials: 'same-origin', cache: 'no-store' })
        .then(function(r){ return r.json(); })
        .then(function(d){
            if (!d || !d.success) throw new Error((d && d.error) || 'Ошибка загрузки');
            var changed = force || !st.data || d.version !== st.version || d.file_error !== st.data.file_error;
            st.data = d; st.version = d.version;
            if (changed) renderChart();
            renderMeta();
        })
        .catch(function(e){
            if (!st.data) { st.data = { file_error: e.message || 'Ошибка загрузки', quarters: [], rows: [] }; renderChart(); }
        })
        .then(function(){ st.busy = false; });
}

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
});
document.addEventListener('visibilitychange', function(){ if (document.visibilityState === 'visible' && isActive()) load(false); });

function boot(){ if (isActive()) activate(); }
if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot); else boot();
})();
"""
