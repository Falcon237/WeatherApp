#!/usr/bin/env python3
"""
Netatmo Daten-Viewer
Liest Netatmo Export-Dateien (Excel/CSV) und zeigt interaktive Charts im Browser.
"""

try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    _HAS_GUI = True
except Exception:
    _HAS_GUI = False
import datetime
import csv
import os
import hashlib
import json
import gzip
import pickle
import sqlite3
import tempfile
import threading
import webbrowser
from collections import defaultdict

import password_lock

try:
    from openpyxl import load_workbook
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

MODULE_COLORS = [
    '#4dc9f6', '#f67019', '#f53794', '#537bc4',
    '#acc236', '#166a8f', '#00a950', '#8549ba',
    '#e8c83a', '#58595b',
]

# Cache-Format-Version, damit bei künftigen Schema-Änderungen alte Caches
# erkannt und ignoriert werden können.
CACHE_VERSION = 1
ARCHIVE_SCHEMA_VERSION = 1


def app_data_folder() -> str:
    """Persistenter Datenordner (Windows: %APPDATA%, sonst ~)."""
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    folder = os.path.join(base, 'NetatmoViewer')
    os.makedirs(folder, exist_ok=True)
    return folder


def cache_path() -> str:
    """Pfad zur persistenten Cache-Datei."""
    folder = app_data_folder()
    return os.path.join(folder, 'cache.pkl.gz')


def archive_path() -> str:
    """Pfad zum dauerhaften SQLite-Archiv."""
    folder = app_data_folder()
    return os.path.join(folder, 'netatmo_archive.sqlite')


def load_cache():
    """Lädt gecachte Daten. Gibt (data, meta) oder (None, None) zurück."""
    path = cache_path()
    if not os.path.isfile(path):
        return None, None
    try:
        with gzip.open(path, 'rb') as f:
            obj = pickle.load(f)
        if not isinstance(obj, dict) or obj.get('version') != CACHE_VERSION:
            return None, None
        return obj.get('data', []), obj.get('meta', {})
    except (OSError, pickle.UnpicklingError, EOFError, ValueError):
        return None, None


def save_cache(data: list, meta: dict) -> str:
    """Speichert Daten + Meta-Info persistent. Gibt den Pfad zurück."""
    path = cache_path()
    obj = {'version': CACHE_VERSION, 'data': data, 'meta': meta}
    with gzip.open(path, 'wb', compresslevel=6) as f:
        pickle.dump(obj, f, protocol=pickle.HIGHEST_PROTOCOL)
    return path


def clear_cache() -> bool:
    """Löscht die Cache-Datei. True wenn etwas gelöscht wurde."""
    path = cache_path()
    if os.path.isfile(path):
        try:
            os.remove(path)
            return True
        except OSError:
            return False
    return False


def _connect_archive() -> sqlite3.Connection:
    path = archive_path()
    conn = sqlite3.connect(path)
    conn.execute('PRAGMA journal_mode=WAL')
    conn.execute('PRAGMA synchronous=NORMAL')
    conn.execute(
        '''CREATE TABLE IF NOT EXISTS measurements (
               ts INTEGER NOT NULL,
               date TEXT NOT NULL,
               module TEXT NOT NULL,
               sensor TEXT NOT NULL,
               value REAL NOT NULL,
               unit TEXT NOT NULL,
               source TEXT NOT NULL,
               imported_at TEXT NOT NULL,
               PRIMARY KEY (ts, module, sensor)
           )''')
    conn.execute(
        'CREATE INDEX IF NOT EXISTS idx_measurements_date '
        'ON measurements(date)')
    conn.execute(
        'CREATE INDEX IF NOT EXISTS idx_measurements_module_sensor '
        'ON measurements(module, sensor)')
    conn.execute(
        '''CREATE TABLE IF NOT EXISTS archive_meta (
               key TEXT PRIMARY KEY,
               value TEXT NOT NULL
           )''')
    conn.execute(
        'INSERT OR REPLACE INTO archive_meta(key, value) VALUES (?, ?)',
        ('schema_version', str(ARCHIVE_SCHEMA_VERSION)))
    return conn


def save_archive(data: list, source: str = '') -> tuple:
    """Speichert Messpunkte dauerhaft in SQLite.
    Gibt (pfad, added_count, duplicate_count) zurück.
    """
    path = archive_path()
    if not data:
        return path, 0, 0

    imported_at = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    rows = []
    for d in data:
        ts = int(d['ts'])
        date = str(d.get('date') or datetime.datetime.fromtimestamp(
            ts / 1000).date().isoformat())
        rows.append((
            ts,
            date,
            str(d.get('module', '') or ''),
            str(d.get('sensor', '') or ''),
            float(d['value']),
            str(d.get('unit', '') or ''),
            source,
            imported_at,
        ))

    conn = _connect_archive()
    try:
        before = conn.total_changes
        conn.executemany(
            '''INSERT OR IGNORE INTO measurements
               (ts, date, module, sensor, value, unit, source, imported_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?)''',
            rows)
        conn.commit()
        added = conn.total_changes - before
        return path, added, len(rows) - added
    finally:
        conn.close()


def load_archive():
    """Lädt Messpunkte aus dem SQLite-Archiv. Gibt (data, meta) zurück."""
    path = archive_path()
    if not os.path.isfile(path):
        return None, None
    try:
        conn = _connect_archive()
        try:
            rows = conn.execute(
                '''SELECT ts, date, module, sensor, value, unit
                 FROM measurements
                 ORDER BY ts''').fetchall()
            sources = [r[0] for r in conn.execute(
                '''SELECT DISTINCT source
                 FROM measurements
                 WHERE source <> ''
                 ORDER BY source''').fetchall()]
        finally:
            conn.close()
    except (OSError, sqlite3.Error, ValueError):
        return None, None

    data = [{
        'ts': int(ts),
        'date': str(date),
        'module': str(module),
        'sensor': str(sensor),
        'value': float(value),
        'unit': str(unit),
    } for ts, date, module, sensor, value, unit in rows]
    meta = {'sources': sources, 'count': len(data), 'path': path}
    return data, meta


def merge_data(existing: list, new: list) -> tuple:
    """Fügt 'new' zu 'existing' hinzu; dedupliziert per (ts, module, sensor).
    Gibt (merged_list, added_count, duplicate_count) zurück.
    """
    seen = {(d['ts'], d['module'], d['sensor']) for d in existing}
    merged = list(existing)
    added = 0
    dupes = 0
    for d in new:
        key = (d['ts'], d['module'], d['sensor'])
        if key in seen:
            dupes += 1
            continue
        seen.add(key)
        merged.append(d)
        added += 1
    merged.sort(key=lambda x: x['ts'])
    return merged, added, dupes

# ─────────────────────────────────────────────
#  Daten laden
# ─────────────────────────────────────────────


def load_data(filepath: str):
    ext = os.path.splitext(filepath)[1].lower()
    rows = []
    if ext in ('.xlsx', '.xls'):
        if not OPENPYXL_AVAILABLE:
            raise ImportError(
                "openpyxl nicht installiert.\n"
                "Bitte CSV-Datei verwenden oder:\n"
                "pip install openpyxl"
            )
        wb = load_workbook(filepath, read_only=True, data_only=True)
        ws_name = 'Alle Sensordaten' if 'Alle Sensordaten' in wb.sheetnames else wb.sheetnames[
            0]
        ws = wb[ws_name]
        headers = None
        for row in ws.iter_rows(values_only=True):
            if headers is None:
                headers = [str(c) if c else '' for c in row]
                continue
            if all(v is None for v in row):
                continue
            rows.append(dict(zip(headers, row)))
        wb.close()
    elif ext == '.csv':
        with open(filepath, 'r', encoding='utf-8-sig') as f:
            rows = list(csv.DictReader(f))
    else:
        raise ValueError(f"Nicht unterstütztes Format: {ext}")

    result = []
    for row in rows:
        try:
            datum = str(row.get('Datum',   '') or '').strip()
            uhrzeit = str(row.get('Uhrzeit', '') or '').strip()
            wert_raw = row.get('Wert', None)
            if not datum or wert_raw is None or str(wert_raw).strip() == '':
                continue
            value = float(wert_raw)
            dt_str = f"{datum} {uhrzeit}" if uhrzeit else datum
            dt = None
            for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M', '%Y-%m-%d',
                        '%d.%m.%Y %H:%M:%S', '%d.%m.%Y %H:%M', '%d.%m.%Y'):
                try:
                    dt = datetime.datetime.strptime(dt_str.strip(), fmt)
                    break
                except ValueError:
                    continue
            if dt is None:
                continue
            result.append({
                'ts':     int(dt.timestamp() * 1000),
                'date':   dt.date().isoformat(),
                'module': str(row.get('Module',   '') or '').strip(),
                'sensor': str(row.get('Messwert', '') or '').strip(),
                'value':  value,
                'unit':   str(row.get('Einheit',  '') or '').strip(),
            })
        except (ValueError, TypeError, KeyError):
            continue
    return result


def aggregate(data, mode: str):
    if mode == 'raw':
        return data
    groups = defaultdict(list)
    for d in data:
        dt = datetime.datetime.fromtimestamp(d['ts'] / 1000)
        bucket = (
            dt.replace(minute=0, second=0, microsecond=0)
            if mode == 'hourly'
            else datetime.datetime.combine(dt.date(), datetime.time())
        )
        groups[(d['module'], d['sensor'], bucket)].append(d['value'])

    units = {(d['module'], d['sensor']): d['unit'] for d in data}
    result = []
    for (module, sensor, dt), vals in groups.items():
        result.append({
            'ts':     int(dt.timestamp() * 1000),
            'date':   dt.date().isoformat(),
            'module': module,
            'sensor': sensor,
            'value':  round(sum(vals) / len(vals), 2),
            'unit':   units.get((module, sensor), ''),
        })
    return sorted(result, key=lambda x: x['ts'])


def prepare_chart_payload(data):
    sensors = sorted({d['sensor'] for d in data})
    modules = sorted({d['module'] for d in data})
    units = {d['sensor']: d['unit'] for d in data}
    colors = {m: MODULE_COLORS[i % len(MODULE_COLORS)]
              for i, m in enumerate(modules)}

    chart_data = {}
    for sensor in sensors:
        chart_data[sensor] = {}
        for module in modules:
            pts = sorted(
                [[d['ts'], d['value']] for d in data
                 if d['sensor'] == sensor and d['module'] == module],
                key=lambda x: x[0]
            )
            if pts:
                chart_data[sensor][module] = pts

    payload = {'sensors': sensors, 'modules': modules,
               'units': units, 'colors': colors, 'data': chart_data}

    public_data, locked_data, locked_modules = password_lock.split_locked_modules(
        chart_data, modules)
    if locked_modules:
        password = password_lock.get_viewer_password()
        payload['data'] = public_data
        payload['locked_modules'] = locked_modules
        if password and locked_data:
            payload['locked_enc'] = password_lock.encrypt_json(
                locked_data, password)

    return payload


# ─────────────────────────────────────────────
#  HTML generieren
# ─────────────────────────────────────────────

HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="de">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Netatmo Daten-Viewer</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-adapter-date-fns@3.0.0/dist/chartjs-adapter-date-fns.bundle.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/hammerjs@2.0.8/hammer.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-zoom@2.0.1/dist/chartjs-plugin-zoom.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
<style>
  :root {
    --bg: #0d1117; --card: #161b22; --border: #30363d;
    --text: #e6edf3; --muted: #8b949e; --accent: #58a6ff;
    --green: #3fb950; --orange: #d29922; --red: #f85149;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { background: var(--bg); color: var(--text); font-family: -apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif; font-size: 14px; }
  header { background: linear-gradient(135deg,#1f2a3c,#0d1117); padding: 18px 24px; border-bottom: 1px solid var(--border); display:flex; align-items:center; gap:12px; }
  header h1 { font-size:20px; font-weight:600; color:var(--accent); }
  header .sub { color:var(--muted); font-size:12px; }
  .layout { display:flex; height:calc(100vh - 106px); }
  [hidden] { display:none !important; }
  .app-tabs { display:flex; gap:4px; padding:0 24px; background:var(--card); border-bottom:1px solid var(--border); }
  .app-tab { padding:10px 16px; background:transparent; border:none; border-bottom:2px solid transparent; color:var(--muted); cursor:pointer; font-size:13px; }
  .app-tab:hover { color:var(--text); }
  .app-tab.active { color:var(--accent); border-bottom-color:var(--accent); }
  .live-view { height:calc(100vh - 106px); min-height:300px; padding:12px 16px 16px; display:flex; flex-direction:column; gap:10px; }
  .live-controls { display:flex; align-items:center; flex-wrap:wrap; gap:8px; }
  .live-controls label { color:var(--muted); font-size:12px; }
  .live-controls input { width:82px; background:#0d1117; border:1px solid var(--border); color:var(--text); padding:6px 8px; border-radius:6px; }
  .live-controls button, .live-nav button { background:#0d1117; border:1px solid var(--border); color:var(--text); border-radius:6px; padding:6px 10px; cursor:pointer; }
  .live-controls button:hover, .live-nav button:hover { border-color:var(--accent); color:var(--accent); }
  .live-status { color:var(--muted); font-size:12px; }
  .live-selection { display:flex; flex-wrap:wrap; gap:8px 20px; align-items:center; padding:8px 10px; border:1px solid #294763; border-radius:10px; background:#0d1d30; }
  .live-selection-group { display:flex; align-items:center; flex-wrap:wrap; gap:6px; }
  .live-selection-label { margin-right:3px; color:#7898b6; font-size:11px; font-weight:700; letter-spacing:.08em; text-transform:uppercase; }
  .live-choice { position:relative; display:inline-flex; align-items:center; gap:5px; padding:5px 9px; border:1px solid #294763; border-radius:16px; color:#91abc4; font-size:12px; cursor:pointer; user-select:none; }
  .live-choice:has(input:checked) { border-color:#527fa3; background:#183650; color:#c2d9ef; }
  .live-choice input { width:14px; height:14px; margin:0; accent-color:#78bce4; }
  .live-stage { flex:1; min-height:0; overflow:hidden; border:1px solid var(--border); border-radius:14px; background:#111827; }
  .live-track { display:flex; width:100%; height:100%; transition:transform .7s cubic-bezier(.22,.7,.25,1); will-change:transform; }
  .live-slide { flex:0 0 100%; display:grid; place-items:center; color:#a9c9e8; font-size:clamp(8rem,36vw,28rem); font-weight:700; line-height:1; user-select:none; }
  .live-room-slide { display:block; padding:clamp(12px,3vw,40px); font-size:initial; }
  .live-room-panel { height:100%; min-height:0; display:flex; flex-direction:column; gap:clamp(8px,1.5vh,18px); padding:clamp(16px,3vw,42px); overflow:hidden; border:1px solid #294763; border-radius:18px; background:radial-gradient(ellipse at 78% 8%,#193a58 0,transparent 42%),linear-gradient(145deg,#10253b,#0b1727 72%); box-shadow:0 18px 55px #02081280; }
  .live-room-heading { display:flex; align-items:center; justify-content:space-between; gap:20px; flex-shrink:0; }
  .live-room-kicker { color:#82a9cc; font-size:clamp(11px,1.2vw,17px); font-weight:700; letter-spacing:.16em; }
  .live-room-heading h2 { margin-top:5px; color:#c2d9ef; font-size:clamp(22px,3.4vw,48px); font-weight:500; letter-spacing:.01em; }
  .live-room-current { display:flex; align-items:baseline; gap:8px; flex-shrink:0; color:#b7d8ee; }
  .live-room-current span { align-self:center; color:#7898b6; font-size:clamp(10px,1vw,15px); font-weight:700; letter-spacing:.12em; }
  .live-room-current strong { color:#a8d4ed; font-size:clamp(48px,10vw,138px); font-weight:400; font-variant-numeric:tabular-nums; line-height:.9; }
  .live-room-current .unit { color:#82a9cc; font-size:clamp(19px,3vw,42px); }
  .live-room-chart-wrap { flex:1; min-height:100px; position:relative; }
  .live-room-footer { display:flex; justify-content:space-between; gap:12px; flex-shrink:0; color:#7898b6; font-size:clamp(11px,1vw,15px); }
  .live-room-target { color:#d8bd83; }
  .live-room-lock { position:absolute; z-index:2; inset:0; display:flex; flex-direction:column; justify-content:center; align-items:center; gap:14px; padding:24px; border-radius:12px; background:#0b1727ed; text-align:center; }
  .live-room-lock h3 { color:#c2d9ef; font-size:clamp(20px,3vw,36px); font-weight:500; }
  .live-room-lock p { max-width:540px; color:#91abc4; font-size:clamp(13px,1.3vw,18px); line-height:1.5; }
  .live-room-lock-row { display:flex; justify-content:center; flex-wrap:wrap; gap:10px; width:min(100%,480px); }
  .live-room-lock input { flex:1; min-width:180px; padding:12px 14px; border:1px solid #355777; border-radius:8px; background:#0d1d30; color:#c2d9ef; font-size:16px; }
  .live-room-lock button { padding:12px 18px; border:1px solid #527fa3; border-radius:8px; background:#183650; color:#c2d9ef; font-size:15px; cursor:pointer; }
  .live-room-lock-msg { min-height:1.4em; color:#91abc4; font-size:13px; }
  .live-room-lock-msg.err { color:#e49b8d; }
  .live-page-panel { position:relative; height:100%; min-height:0; display:flex; flex-direction:column; gap:clamp(10px,2vh,22px); padding:clamp(18px,3vw,44px); overflow:hidden; border:1px solid #294763; border-radius:18px; background:radial-gradient(ellipse at 80% 0,#183650 0,transparent 40%),linear-gradient(145deg,#10253b,#0b1727 72%); }
  .live-page-head { display:flex; justify-content:space-between; align-items:flex-end; gap:18px; flex-shrink:0; }
  .live-page-head h2 { margin-top:5px; color:#c2d9ef; font-size:clamp(24px,3.6vw,50px); font-weight:500; }
  .live-page-value { color:#b7d8ee; font-size:clamp(42px,8vw,104px); line-height:.95; font-weight:400; font-variant-numeric:tabular-nums; white-space:nowrap; }
  .live-page-value small { margin-left:5px; color:#82a9cc; font-size:.38em; }
  .live-page-chart-wrap { flex:1; min-height:100px; position:relative; }
  .live-page-chart-wrap canvas { display:block; width:100% !important; height:100% !important; }
  .live-comparison-values { display:flex; flex-wrap:wrap; gap:8px; flex-shrink:0; }
  .live-comparison-value { display:flex; flex-direction:column; gap:4px; min-width:110px; padding:8px 12px; border:1px solid #294763; border-left:3px solid var(--room-color,#78bce4); border-radius:8px; background:#0c1c2d; }
  .live-comparison-value span { color:#91abc4; font-size:clamp(10px,.9vw,13px); }
  .live-comparison-value strong { color:#c2d9ef; font-size:clamp(17px,2vw,27px); font-weight:500; font-variant-numeric:tabular-nums; }
  .live-page-footer { display:flex; justify-content:space-between; gap:10px; color:#7898b6; font-size:clamp(11px,1vw,15px); flex-shrink:0; }
  .heat-stats { display:grid; grid-template-columns:repeat(5,minmax(0,1fr)); gap:clamp(8px,1.2vw,16px); flex-shrink:0; }
  .heat-stat { display:flex; flex-direction:column; gap:4px; min-width:0; padding:clamp(8px,1.2vw,16px); border:1px solid #294763; border-left:3px solid var(--c,#78bce4); border-radius:10px; background:linear-gradient(145deg,#122b42,#0c1c2d); }
  .heat-stat .label { color:#87a9c8; font-size:clamp(10px,.95vw,13px); letter-spacing:.06em; text-transform:uppercase; }
  .heat-stat .value { color:#d3e6f6; font-size:clamp(20px,2.8vw,40px); line-height:1.05; font-variant-numeric:tabular-nums; }
  .heat-stat .value small { font-size:.45em; color:#87a9c8; margin-left:3px; }
  .heat-stat .detail { color:#91abc4; font-size:clamp(10px,.95vw,13px); min-height:1.2em; }
  .heat-range { display:flex; gap:6px; }
  .heat-range button { padding:5px 12px; border:1px solid #294763; border-radius:8px; background:#0c1c2d; color:#91abc4; cursor:pointer; font:inherit; font-size:clamp(11px,1vw,14px); }
  .heat-range button.active { background:#1c4263; color:#d3e6f6; border-color:#4d91be; }
  @media (max-width:700px) { .heat-stats { grid-template-columns:repeat(2,minmax(0,1fr)); } }
  .heat-control { display:flex; flex-wrap:wrap; align-items:center; gap:6px; flex-shrink:0; color:#91abc4; font-size:13px; }
  .heat-control[hidden] { display:none; }
  .live-page-panel[data-heat-room] { overflow-y:auto; scrollbar-width:thin; }
  .heat-control button, .heat-control input, .heat-control select { height:30px; border:1px solid #355777; border-radius:6px; background:#0d1d30; color:#d3e6f6; font:inherit; }
  .heat-control button { min-width:30px; padding:0 10px; border-color:#527fa3; background:#183650; cursor:pointer; }
  .heat-control button:disabled { opacity:.5; cursor:default; }
  .heat-control input { width:3.8em; padding:0 6px; text-align:center; font-variant-numeric:tabular-nums; }
  .heat-control input[data-heat-target] { font-size:16px; font-weight:600; }
  .heat-combo { display:inline-flex; }
  .heat-combo input { width:3em; border-radius:6px 0 0 6px; }
  .heat-combo select { width:24px; border-left:0; border-radius:0 6px 6px 0; cursor:pointer; }
  @media (max-width:700px) { .heat-control > span:first-child { display:none; } .heat-control button, .heat-control input, .heat-control select { height:34px; } .heat-control input { font-size:16px; } }
  .live-analysis-grid { flex:1; min-height:0; display:grid; grid-template-columns:repeat(3,minmax(0,1fr)); grid-template-rows:repeat(2,minmax(0,1fr)); gap:clamp(10px,1.8vw,24px); }
  .live-analysis-card { display:flex; flex-direction:column; justify-content:center; gap:8px; min-width:0; padding:clamp(12px,2vw,26px); border:1px solid #294763; border-radius:14px; background:linear-gradient(145deg,#122b42,#0c1c2d); }
  .live-analysis-card .label { color:#87a9c8; font-size:clamp(11px,1.15vw,16px); letter-spacing:.07em; text-transform:uppercase; }
  .live-analysis-card .value { color:#b7d8ee; font-size:clamp(26px,4vw,56px); line-height:1; font-variant-numeric:tabular-nums; }
  .live-analysis-card .detail { color:#91abc4; font-size:clamp(11px,1.1vw,15px); }
  .live-analysis-card.index { grid-column:span 2; }
  .live-index-meter { height:clamp(10px,1.4vh,16px); overflow:hidden; border-radius:99px; background:#071321; }
  .live-index-meter span { display:block; width:0; height:100%; border-radius:inherit; background:linear-gradient(90deg,#547d9d,#78bce4); transition:width .5s ease; }
  .live-analysis-summary { display:flex; align-items:center; padding:clamp(12px,2vw,26px); border:1px solid #294763; border-radius:14px; background:#0c1c2d; color:#a9c9e8; font-size:clamp(13px,1.4vw,19px); line-height:1.5; }
  .live-page-lock { position:absolute; z-index:2; inset:0; display:grid; place-items:center; padding:24px; border-radius:12px; background:#0b1727ed; color:#91abc4; text-align:center; font-size:clamp(15px,2vw,24px); }
  .live-page-lock input { flex:1; min-width:180px; padding:12px 14px; border:1px solid #355777; border-radius:8px; background:#0d1d30; color:#c2d9ef; font-size:16px; }
  .live-page-lock button { padding:12px 18px; border:1px solid #527fa3; border-radius:8px; background:#183650; color:#c2d9ef; font-size:15px; cursor:pointer; }
  .live-page-lock[hidden] { display:none; }
  body.live-fullscreen .live-room-slide { padding:clamp(8px,1.5vw,24px); }
  body.live-fullscreen .live-room-panel { border-radius:0; }
  body.live-fullscreen .live-room-current strong { font-size:clamp(56px,12vh,150px); }
  body.live-fullscreen .live-page-slide { padding:clamp(8px,1.5vw,24px); }
  body.live-fullscreen .live-page-panel { border-radius:0; }
  .live-stage { touch-action:pan-y; }
  .live-track.dragging { transition:none; }
  .live-page-panel, .live-room-panel { isolation:isolate; width:100%; justify-self:stretch; }
  .live-slide[data-room] .live-page-panel { border-left:clamp(6px,1vw,14px) solid var(--room); background:radial-gradient(ellipse at 80% 0,color-mix(in srgb,var(--room) 22%,#0b1727) 0,transparent 45%),linear-gradient(145deg,#10253b,#0b1727 72%); }
  .room-watermark { position:absolute; z-index:-1; right:-2%; bottom:-6%; width:min(46vh,40vw); height:min(46vh,40vw); color:var(--room); opacity:.07; pointer-events:none; }
  .room-watermark svg, .room-badge svg { width:100%; height:100%; fill:none; stroke:currentColor; stroke-width:2.6; stroke-linecap:round; stroke-linejoin:round; }
  .room-badge { display:inline-flex; align-items:center; gap:clamp(8px,1.2vw,16px); color:var(--room); letter-spacing:.04em; }
  .room-badge .ic { flex:0 0 auto; width:clamp(34px,4.4vw,64px); height:clamp(34px,4.4vw,64px); padding:clamp(6px,.8vw,11px); border-radius:50%; background:color-mix(in srgb,var(--room) 20%,transparent); border:2px solid var(--room); }
  .room-badge .nm { font-size:clamp(18px,2.6vw,38px); font-weight:700; text-transform:uppercase; }
  .live-nav .live-dot { display:inline-flex; align-items:center; gap:6px; }
  .live-nav .live-dot .ic { width:18px; height:18px; color:var(--room,#78bce4); }
  .live-nav .live-dot .ic svg { width:100%; height:100%; fill:none; stroke:currentColor; stroke-width:3; stroke-linecap:round; stroke-linejoin:round; }
  .live-nav .live-dot.active .ic { color:#fff; }
  .live-exit-fs { display:none; }
  body.live-fullscreen .live-exit-fs.live-pause-fs { right:74px; font-size:22px; }
  body.live-fullscreen .live-exit-fs { display:grid; place-items:center; position:fixed; top:10px; right:10px; z-index:60; width:54px; height:54px; border-radius:50%; border:1px solid #527fa3; background:#0b1727d9; color:#c2d9ef; font-size:26px; line-height:1; cursor:pointer; }
  body.live-fullscreen .live-exit-fs:active { background:var(--accent); }
  /* Übersicht */
  .ov-panel, .world-panel { font-size:16px; overflow:auto; }
  .ov-top { display:grid; grid-template-columns:minmax(0,1.5fr) minmax(0,1fr) minmax(0,1fr); gap:clamp(8px,1.4vw,18px); flex-shrink:0; }
  .ov-card { display:flex; flex-direction:column; justify-content:center; gap:clamp(4px,.8vh,10px); min-width:0; padding:clamp(10px,1.6vw,22px); border:1px solid #294763; border-radius:14px; background:linear-gradient(145deg,#122b42,#0c1c2d); }
  .ov-card-title { color:#87a9c8; font-size:clamp(10px,1vw,14px); letter-spacing:.1em; text-transform:uppercase; font-weight:700; }
  .ov-time { color:#d6ebfa; font-size:clamp(44px,min(10.5vw,17vh),150px); font-weight:300; line-height:.95; font-variant-numeric:tabular-nums; white-space:nowrap; }
  .ov-time small { margin-left:.12em; color:#78a3c6; font-size:.38em; }
  .ov-weekday { color:#e8c97f; font-size:clamp(20px,3.4vw,48px); font-weight:600; }
  .ov-date { color:#b7d8ee; font-size:clamp(15px,2.1vw,30px); }
  .ov-chips { display:flex; flex-wrap:wrap; gap:8px; margin-top:4px; }
  .ov-chip { padding:5px 12px; border:1px solid #355777; border-radius:99px; background:#0d1d30; color:#91abc4; font-size:clamp(12px,1.4vw,20px); }
  .ov-chip b { color:#d6ebfa; font-weight:600; }
  .ov-sun-svg { width:100%; max-height:clamp(60px,12vh,130px); }
  .ov-rows { display:grid; grid-template-columns:auto 1fr; gap:2px 14px; color:#91abc4; font-size:clamp(12px,1.35vw,19px); }
  .ov-rows b { color:#d6ebfa; font-weight:600; text-align:right; font-variant-numeric:tabular-nums; }
  .ov-moon-row { display:flex; align-items:center; gap:clamp(10px,1.5vw,20px); }
  .ov-moon-svg { flex:0 0 auto; width:clamp(54px,8vw,110px); height:clamp(54px,8vw,110px); }
  .ov-moon-name { color:#e9e3c8; font-size:clamp(15px,1.9vw,27px); font-weight:600; }
  .ov-moon-sub { color:#91abc4; font-size:clamp(12px,1.3vw,18px); }
  .ov-rooms { flex:1; min-height:0; display:grid; grid-template-columns:repeat(auto-fit,minmax(190px,1fr)); gap:clamp(8px,1.4vw,18px); }
  .ov-room { display:flex; flex-direction:column; justify-content:center; gap:clamp(4px,.8vh,10px); min-width:0; padding:clamp(10px,1.4vw,20px); border:1px solid #294763; border-left:clamp(5px,.7vw,10px) solid var(--room); border-radius:14px; background:linear-gradient(145deg,color-mix(in srgb,var(--room) 14%,#0f2237),#0c1c2d); }
  .ov-room-head { display:flex; align-items:center; gap:10px; color:var(--room); font-weight:700; letter-spacing:.06em; text-transform:uppercase; font-size:clamp(12px,1.5vw,21px); }
  .ov-room-head .ic { width:clamp(24px,2.6vw,38px); height:clamp(24px,2.6vw,38px); flex:0 0 auto; }
  .ov-room-head .ic svg { width:100%; height:100%; fill:none; stroke:currentColor; stroke-width:2.6; stroke-linecap:round; stroke-linejoin:round; }
  .ov-room-temp { color:#d6ebfa; font-size:clamp(32px,5.6vw,80px); line-height:1; font-variant-numeric:tabular-nums; }
  .ov-room-temp small { margin-left:4px; color:#82a9cc; font-size:.38em; }
  .ov-room-sub { display:flex; flex-wrap:wrap; gap:4px 16px; color:#91abc4; font-size:clamp(12px,1.35vw,19px); }
  .ov-room-sub b { color:#d6ebfa; font-weight:600; font-variant-numeric:tabular-nums; }
  .ov-room-sub .ok b { color:#7fd49a; } .ov-room-sub .warn b { color:#e8c97f; } .ov-room-sub .bad b { color:#ef8f80; }
  .ov-room-lock { color:#7898b6; font-size:clamp(13px,1.5vw,20px); }
  /* Weltzeit */
  .world-grid { flex:1; display:grid; grid-template-columns:repeat(var(--cols,4),minmax(0,1fr)); grid-auto-rows:minmax(min-content,1fr); gap:clamp(8px,1.2vw,16px); }
  .world-card { display:flex; align-items:center; gap:clamp(8px,1.2vw,16px); min-width:0; padding:clamp(8px,1.1vw,16px); border:1px solid #294763; border-radius:14px; background:linear-gradient(145deg,#122b42,#0c1c2d); }
  .world-card.night { background:linear-gradient(145deg,#0d1830,#070f1e); }
  .world-card.home { border-color:#e8c97f; }
  .world-clock { flex:0 0 auto; width:calc(var(--ws,1) * clamp(46px,min(6.2vw,10vh),92px)); height:calc(var(--ws,1) * clamp(46px,min(6.2vw,10vh),92px)); }
  .world-clock .face { fill:#0b1727; stroke:#355777; stroke-width:3; }
  .world-card.night .world-clock .face { fill:#050a14; }
  .world-clock .tick { stroke:#4a6d8c; stroke-width:2; }
  .world-clock .hand { stroke:#c2d9ef; stroke-linecap:round; transform-origin:50px 50px; }
  .world-clock .hh { stroke-width:5; } .world-clock .mm { stroke-width:3.5; }
  .world-info { min-width:0; display:flex; flex-direction:column; gap:2px; }
  .world-city { color:#b7d8ee; font-size:calc(var(--ws,1) * clamp(13px,min(1.6vw,2.8vh),23px)); font-weight:600; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .world-card.home .world-city { color:#e8c97f; }
  .world-time { color:#e6f3fc; font-size:calc(var(--ws,1) * clamp(24px,min(3.6vw,6.4vh),54px)); line-height:1; font-variant-numeric:tabular-nums; }
  .world-sub { color:#7f9fbc; font-size:calc(var(--ws,1) * clamp(10px,min(1.1vw,2vh),15px)); white-space:nowrap; }
  @media (max-width:800px) { .ov-top { grid-template-columns:1fr; } .world-grid { grid-template-columns:repeat(2,minmax(0,1fr)) !important; } }
  .live-selection[hidden] { display:none; }
  .live-selection-head { display:inline-flex; align-items:center; gap:6px; margin-right:6px; }
  .live-bulk { padding:3px 10px; border:1px solid #355777; border-radius:12px; background:#0d1d30; font-size:11px; color:#b7d8ee; cursor:pointer; }
  .live-bulk:hover { border-color:var(--accent); color:var(--accent); }
  .live-track { transition:transform .7s cubic-bezier(.22,.7,.25,1), opacity .2s ease; }
  .live-track.fading { opacity:0; }
  .world-card { position:relative; }
  .live-co2-toggle { padding:6px 14px; border:1px solid #355777; border-radius:99px; background:#0d1d30; color:#b7d8ee; font-size:clamp(12px,1.2vw,16px); cursor:pointer; }
  .live-co2-toggle.active { background:#3a3320; border-color:#d8bd83; color:#f0dca8; }
  .world-grip { position:absolute; left:3px; top:3px; width:30px; height:30px; display:grid; place-items:center; border-radius:8px; color:#6f8ca8; font-size:18px; line-height:1; cursor:grab; touch-action:none; user-select:none; z-index:2; }
  .world-grip:hover { color:#e6f3fc; background:#0b1727; }
  .world-card.dragging { opacity:.8; outline:2px solid #e8c97f; transform:scale(1.03); z-index:5; cursor:grabbing; }
  .world-views .world-sort { border-color:#e8c97f; color:#e8c97f; }
  .world-x { position:absolute; top:5px; right:6px; width:34px; height:34px; border-radius:50%; border:1px solid transparent; background:transparent; color:#6f8ca8; font-size:18px; line-height:1; cursor:pointer; }
  .world-x:hover, .world-x:active { border-color:#527fa3; color:#e6f3fc; background:#0b1727; }
  .world-hidden { display:flex; flex-wrap:wrap; align-items:center; gap:8px; flex-shrink:0; color:#7898b6; font-size:13px; }
  .world-hidden button { padding:5px 12px; border:1px solid #355777; border-radius:99px; background:#0d1d30; color:#b7d8ee; font-size:13px; cursor:pointer; }
  .world-empty { grid-column:1/-1; display:grid; place-items:center; color:#7898b6; font-size:clamp(14px,1.6vw,22px); }
  .pc-view { display:flex; flex-direction:column; gap:12px; padding:16px 24px; }
  .pc-view[hidden] { display:none; }
  .pc-controls, .pc-row { display:flex; flex-wrap:wrap; align-items:center; gap:8px; }
  .pc-controls label { color:var(--muted); font-size:12px; display:inline-flex; align-items:center; gap:6px; }
  .pc-view select, .pc-view input[type=date] { background:#0d1117; border:1px solid var(--border); color:var(--text); padding:7px 8px; border-radius:6px; font-size:13px; }
  .pc-view button { background:#0d1117; border:1px solid var(--border); color:var(--text); border-radius:6px; padding:7px 11px; cursor:pointer; font-size:13px; }
  .pc-view button:hover { border-color:var(--accent); color:var(--accent); }
  .pc-rows { display:flex; flex-direction:column; gap:8px; }
  .pc-row { padding:8px 10px; border:1px solid var(--border); border-left:6px solid var(--c); border-radius:8px; background:var(--card); }
  .pc-row .pc-sep { color:var(--muted); }
  .pc-chart-wrap { position:relative; height:min(62vh,580px); min-height:300px; padding:10px; border:1px solid var(--border); border-radius:10px; background:var(--card); }
  .pc-msg { color:var(--muted); font-size:13px; }
  .pc-table table { width:100%; border-collapse:collapse; font-size:13px; }
  .pc-table th, .pc-table td { padding:6px 10px; border-bottom:1px solid var(--border); text-align:right; white-space:nowrap; }
  .pc-table th:first-child, .pc-table td:first-child { text-align:left; }
  .pc-table th { color:var(--muted); font-weight:600; }
  .pc-dot { display:inline-block; width:10px; height:10px; margin-right:7px; border-radius:50%; background:var(--c); }
  .world-views { display:inline-flex; gap:6px; margin-left:12px; vertical-align:middle; }
  .world-views button { padding:5px 12px; border:1px solid #355777; border-radius:99px; background:#0d1d30; color:#91abc4; font-size:13px; cursor:pointer; }
  .world-views button.active { background:#183650; border-color:#527fa3; color:#e6f3fc; }
  .wc-wrap { flex:1; min-height:0; display:flex; flex-direction:column; gap:6px; }
  .wc-svg { flex:1; min-height:0; width:100%; display:block; }
  .wc-svg text { font-family:inherit; }
  .wc-name { fill:#b7d8ee; font-size:12px; font-weight:600; }
  .wc-time { fill:#e6f3fc; font-size:19px; font-weight:700; font-variant-numeric:tabular-nums; }
  .wc-sub { fill:#7f9fbc; font-size:10.5px; }
  .wc-home .wc-name { fill:#e8c97f; }
  .wc-x { fill:#6f8ca8; font-size:12px; cursor:pointer; }
  .wc-note { color:#7898b6; font-size:clamp(11px,1.1vw,14px); text-align:center; }
  .live-nav { display:flex; justify-content:center; align-items:center; flex-wrap:wrap; gap:8px; max-height:96px; overflow-y:auto; }
  .live-nav .live-dot { width:auto; min-width:42px; height:34px; padding:0 12px; border-radius:18px; color:var(--muted); }
  .live-nav .live-dot.active { color:#fff; background:var(--accent); border-color:var(--accent); }
  body.live-fullscreen { overflow:hidden; }
  body.live-fullscreen header,
  body.live-fullscreen .app-tabs,
  body.live-fullscreen .live-controls,
  body.live-fullscreen .live-selection,
  body.live-fullscreen .live-nav { display:none; }
  body.live-fullscreen .live-view { height:100vh; min-height:0; padding:0; gap:0; }
  body.live-fullscreen .live-stage { border:0; border-radius:0; }
  body.live-fullscreen .live-slide { font-size:min(80vh, 80vw); }
  @media (max-width:600px) {
    .app-tabs { padding:0 12px; }
    .live-view { padding:10px; }
    .live-controls { gap:6px; }
    .live-room-heading { align-items:flex-start; }
    .live-room-current { flex-wrap:wrap; justify-content:flex-end; gap:4px; }
    .live-room-current span { width:100%; text-align:right; }
    .live-room-footer { font-size:11px; }
    .live-page-head { align-items:flex-start; }
    .live-analysis-grid { grid-template-columns:repeat(2,minmax(0,1fr)); }
    .live-analysis-card.index { grid-column:span 2; }
  }

  /* Sidebar */
  .sidebar { width:260px; min-width:220px; background:var(--card); border-right:1px solid var(--border); padding:16px; overflow-y:auto; flex-shrink:0; }
  .sidebar h3 { font-size:11px; text-transform:uppercase; letter-spacing:.8px; color:var(--muted); margin-bottom:8px; margin-top:16px; }
  .sidebar h3:first-child { margin-top:0; }
  .date-row { display:flex; flex-direction:column; gap:4px; margin-bottom:6px; }
  .date-row label { font-size:12px; color:var(--muted); }
  .date-row input[type=date] { background:#0d1117; border:1px solid var(--border); color:var(--text); padding:5px 8px; border-radius:6px; width:100%; font-size:13px; }
  .date-row input[type=date]:focus { outline:none; border-color:var(--accent); }
  .chips { display:flex; flex-wrap:wrap; gap:5px; margin-bottom:8px; }
  .chip { padding:3px 10px; border-radius:20px; border:1.5px solid; cursor:pointer; font-size:12px; font-weight:500; transition:.15s; user-select:none; }
  .chip.off { opacity:.35; }
  .agg-row { display:flex; gap:4px; margin-bottom:4px; }
  .agg-btn { flex:1; padding:5px; background:#0d1117; border:1px solid var(--border); color:var(--muted); border-radius:6px; cursor:pointer; font-size:12px; transition:.15s; }
  .agg-btn.active { background:var(--accent); border-color:var(--accent); color:#fff; }
  .btn-apply { width:100%; margin-top:16px; padding:9px; background:var(--accent); border:none; color:#fff; border-radius:8px; cursor:pointer; font-weight:600; font-size:13px; transition:.15s; }
  .btn-apply:hover { opacity:.85; }
  .btn-reset { width:100%; margin-top:6px; padding:7px; background:transparent; border:1px solid var(--border); color:var(--muted); border-radius:8px; cursor:pointer; font-size:12px; }

  /* Main */
  .main { flex:1; overflow-y:auto; padding:16px; display:flex; flex-direction:column; gap:16px; }

  /* Charts */
  .chart-card { background:var(--card); border:1px solid var(--border); border-radius:12px; padding:16px; }
  .chart-header { display:flex; justify-content:space-between; align-items:center; margin-bottom:12px; }
  .chart-header h2 { font-size:15px; font-weight:600; }
  .chart-header .unit-badge { background:#0d1117; border:1px solid var(--border); border-radius:6px; padding:2px 8px; font-size:11px; color:var(--muted); }
  .chart-wrap { position:relative; height:260px; }
  .chart-wrap.tall { height:340px; }
  .chart-hint { font-size:11px; color:var(--muted); text-align:right; margin-top:6px; }
  .no-data { color:var(--muted); font-size:13px; padding:20px; text-align:center; }

  /* Presets */
  .preset-row { display:flex; gap:4px; margin-bottom:6px; flex-wrap:wrap; }
  .preset-btn { flex:1; min-width:42px; padding:4px; background:#0d1117; border:1px solid var(--border); color:var(--muted); border-radius:6px; cursor:pointer; font-size:11px; }
  .preset-btn:hover { color:var(--accent); border-color:var(--accent); }
  .preset-btn.active-range { color:var(--accent); border-color:var(--accent); background:#1c2a3a; font-weight:600; }

  /* Tabs */
  .tabs { display:flex; gap:4px; border-bottom:1px solid var(--border); margin-bottom:4px; }
  .tab { padding:8px 14px; background:transparent; border:none; color:var(--muted); cursor:pointer; font-size:13px; font-weight:500; border-bottom:2px solid transparent; transition:.15s; }
  .tab:hover { color:var(--text); }
  .tab.active { color:var(--accent); border-bottom-color:var(--accent); }
  .view { display:flex; flex-direction:column; gap:16px; }
  .view.hidden { display:none; }

  /* Records / Tables */
  .records-grid { display:grid; grid-template-columns:repeat(auto-fit, minmax(360px, 1fr)); gap:12px; }
  .rec-card { background:var(--card); border:1px solid var(--border); border-radius:12px; padding:14px; }
  .rec-card h3 { font-size:14px; font-weight:600; margin-bottom:10px; color:var(--accent); display:flex; justify-content:space-between; align-items:center; }
  .rec-card h3 .badge { font-size:11px; color:var(--muted); font-weight:400; }
  .rec-table { width:100%; border-collapse:collapse; font-size:12px; }
  .rec-table th { text-align:left; color:var(--muted); font-weight:500; padding:4px 6px; border-bottom:1px solid var(--border); font-size:11px; text-transform:uppercase; }
  .rec-table td { padding:5px 6px; border-bottom:1px solid #1f242c; }
  .rec-table td.val { font-weight:600; color:var(--accent); text-align:right; white-space:nowrap; }
  .rec-table td.max { color:var(--red); }
  .rec-table td.min { color:var(--accent); }
  .rec-table tr:hover { background:#1a1f27; }

  /* Trend panel */
  .trend-controls { display:flex; flex-wrap:wrap; gap:8px; align-items:center; background:var(--card); border:1px solid var(--border); border-radius:10px; padding:10px 14px; }
  .trend-controls label { color:var(--muted); font-size:12px; }
  .trend-controls select { background:#0d1117; border:1px solid var(--border); color:var(--text); padding:4px 8px; border-radius:6px; font-size:12px; }
  .trend-info { display:flex; flex-wrap:wrap; gap:8px; margin-top:10px; }
  .trend-info .pill { background:#0d1117; border:1px solid var(--border); border-radius:14px; padding:4px 10px; font-size:11px; color:var(--muted); }
  .trend-info .pill b { color:var(--text); font-weight:600; }
  .trend-info .pill.up b { color:var(--red); }
  .trend-info .pill.down b { color:var(--green); }

  /* Year chips for YoY selector */
  .year-chips { display:flex; flex-wrap:wrap; gap:6px; align-items:center; margin:8px 0 4px; }
  .year-chips .label { color:var(--muted); font-size:12px; margin-right:4px; }
  .year-chip { background:#0d1117; border:1px solid var(--border); color:var(--muted); padding:3px 10px; border-radius:14px; cursor:pointer; font-size:11px; font-weight:600; transition:.15s; user-select:none; display:inline-flex; align-items:center; gap:6px; }
  .year-chip:hover { color:var(--text); }
  .year-chip.active { background:var(--accent); border-color:var(--accent); color:#fff; }
  .year-chip .swatch { width:10px; height:10px; border-radius:50%; display:inline-block; border:1px solid rgba(255,255,255,.25); }
  .year-chips .link-btn { background:transparent; border:none; color:var(--accent); cursor:pointer; font-size:11px; padding:3px 6px; }
  .year-chips .link-btn:hover { text-decoration:underline; }

  /* Heatmap */
  .heatmap-card { background:var(--card); border:1px solid var(--border); border-radius:12px; padding:14px; overflow-x:auto; }
  .heatmap { border-collapse:collapse; font-size:11px; margin-top:10px; }
  .heatmap th, .heatmap td { padding:4px 6px; text-align:center; border:1px solid var(--bg); min-width:42px; }
  .heatmap th { color:var(--muted); font-weight:500; background:transparent; }
  .heatmap td.year-label { color:var(--muted); font-weight:600; background:transparent; min-width:50px; }
  .heatmap td.cell { color:#fff; font-weight:500; cursor:default; }
  .heatmap td.cell.empty { background:#0d1117; color:var(--muted); }
  .heatmap-legend { display:flex; align-items:center; gap:8px; margin-top:8px; font-size:11px; color:var(--muted); }
  .legend-bar { width:160px; height:10px; border-radius:3px; background:linear-gradient(to right, #1e3a8a, #58a6ff, #f0e442, #f59e0b, #dc2626); }
  .legend-bar.diverging { background:linear-gradient(to right, #1e3a8a, #58a6ff, #f0f6fc, #f59e0b, #b91c1c); }
  /* Season heatmap highlights */
  .heatmap td.cell.hot-record  { box-shadow: inset 0 0 0 2px #ffd700; font-weight:700; }
  .heatmap td.cell.cold-record { box-shadow: inset 0 0 0 2px #00e0ff; font-weight:700; }
  .heatmap tr.year-warmest td.year-label::after { content:' 🔥'; }
  .heatmap tr.year-coldest td.year-label::after { content:' 🥶'; }
  .heatmap tr.year-warmest td.year-label { color:#f85149; }
  .heatmap tr.year-coldest td.year-label { color:#58a6ff; }

  /* Threshold slider */
  .thr-slider-row { display:flex; align-items:center; gap:12px; margin:10px 0 6px; flex-wrap:wrap; }
  .thr-slider-row label { color:var(--muted); font-size:12px; min-width:120px; }
  .thr-slider-row input[type=range] { flex:1; min-width:200px; accent-color:var(--accent); height:6px; cursor:pointer; }
  .thr-slider-row .thr-val { background:var(--accent); color:#fff; padding:3px 10px; border-radius:14px; font-weight:600; font-size:12px; min-width:60px; text-align:center; }
  .thr-slider-row .thr-info { color:var(--muted); font-size:11px; }
  .thr-slider-row.compare-row label { display:flex; align-items:center; gap:6px; min-width:120px; }
  .thr-slider-row.compare-row input[type=checkbox] { accent-color:var(--accent); }
  .thr-slider-row .thr-val.compare { background:#30363d; color:var(--text); }
  .insight-pills { display:flex; flex-wrap:wrap; gap:8px; margin:8px 0 10px; }
  .insight-pill { background:#0d1117; border:1px solid var(--border); border-radius:14px; padding:4px 10px; font-size:11px; color:var(--muted); }
  .insight-pill b { color:var(--text); }
  .insight-pill.hot b { color:var(--red); }
  .insight-pill.trop b { color:#bc8cff; }

  /* Rekord-Rangliste */
  .rank-stats { display:grid; grid-template-columns:repeat(auto-fit, minmax(130px,1fr)); gap:10px; margin-bottom:12px; }
  .rank-stat { background:#0d1117; border:1px solid var(--border); border-radius:10px; padding:10px 14px; }
  .rank-stat .label { font-size:11px; color:var(--muted); margin-bottom:4px; }
  .rank-stat .value { font-size:22px; font-weight:700; color:var(--text); }
  .rank-stat .value .unit { font-size:13px; font-weight:500; color:var(--muted); margin-left:2px; }
  .rank-legend { display:flex; flex-wrap:wrap; gap:16px; margin-bottom:10px; font-size:12px; color:var(--muted); }
  .rank-legend .swatch { width:10px; height:10px; border-radius:3px; display:inline-block; margin-right:5px; vertical-align:middle; }
  .rank-year-badges { display:flex; flex-wrap:wrap; gap:6px; margin-top:12px; }
  .rank-year-badge { background:#0d1117; border:1px solid var(--border); border-radius:8px; padding:6px 10px; font-size:11px; color:var(--muted); text-align:center; min-width:44px; }
  .rank-year-badge .y { font-weight:600; color:var(--text); display:block; }
  .rank-year-badge.current { border-color:var(--red); background:#2a1512; }
  .rank-year-badge.current .y { color:var(--red); }

  /* Innenraum-Passwortsperre */
  .lock-panel { background:#0d1117; border:1px solid var(--border); border-radius:8px; padding:10px; margin:8px 0 12px; }
  .lock-row { display:flex; gap:6px; }
  .lock-row input[type=password] { flex:1; min-width:0; background:var(--bg); border:1px solid var(--border); color:var(--text); border-radius:6px; padding:6px 8px; font-size:12px; }
  .lock-btn { background:var(--accent); border:none; color:#fff; border-radius:6px; padding:6px 10px; font-size:12px; cursor:pointer; white-space:nowrap; }
  .lock-btn:hover { opacity:.85; }
  .lock-msg { font-size:11px; color:var(--muted); margin-top:6px; }
  .lock-msg.ok  { color:var(--green); }
  .lock-msg.err { color:var(--red); }

  /* ── Indoor Komfort-Cockpit ── */
  .cockpit-grid { display:grid; grid-template-columns:repeat(auto-fill,minmax(155px,1fr)); gap:12px; margin-bottom:16px; }
  .cockpit-card { background:var(--card); border:2px solid var(--border); border-radius:12px; padding:14px 12px; text-align:center; position:relative; overflow:hidden; transition:.2s; }
  .cockpit-card::before { content:''; position:absolute; top:0; left:0; right:0; height:4px; }
  .cockpit-card.ck-ok::before  { background:var(--green); }
  .cockpit-card.ck-warn::before { background:var(--orange); }
  .cockpit-card.ck-bad::before  { background:var(--red); }
  .cockpit-card.ck-na::before   { background:var(--muted); }
  .cockpit-card.ck-ok  { border-color:#3fb95040; }
  .cockpit-card.ck-warn { border-color:#d2992240; }
  .cockpit-card.ck-bad  { border-color:#f8514940; }
  .ck-icon  { font-size:28px; line-height:1.2; margin-bottom:5px; }
  .ck-label { font-size:10px; color:var(--muted); text-transform:uppercase; letter-spacing:.7px; margin-bottom:6px; }
  .ck-val   { font-size:21px; font-weight:700; margin-bottom:7px; }
  .cockpit-card.ck-ok  .ck-val { color:var(--green); }
  .cockpit-card.ck-warn .ck-val { color:var(--orange); }
  .cockpit-card.ck-bad  .ck-val { color:var(--red); }
  .cockpit-card.ck-na  .ck-val { color:var(--muted); }
  .ck-bar-bg   { background:#0d1117; border-radius:4px; height:5px; margin-bottom:6px; overflow:hidden; }
  .ck-bar-fill { height:100%; border-radius:4px; transition:width .6s ease; }
  .cockpit-card.ck-ok  .ck-bar-fill { background:var(--green); }
  .cockpit-card.ck-warn .ck-bar-fill { background:var(--orange); }
  .cockpit-card.ck-bad  .ck-bar-fill { background:var(--red); }
  .ck-status { font-size:11px; font-weight:600; }
  .cockpit-card.ck-ok  .ck-status { color:var(--green); }
  .cockpit-card.ck-warn .ck-status { color:var(--orange); }
  .cockpit-card.ck-bad  .ck-status { color:var(--red); }
  .cockpit-card.ck-na  .ck-status { color:var(--muted); }
  .comfort-info { display:flex; flex-wrap:wrap; gap:8px; margin-bottom:16px; }
  .comfort-pill { background:#0d1117; border:1px solid var(--border); border-radius:14px; padding:5px 12px; font-size:12px; color:var(--muted); }
  .comfort-pill.good { border-color:var(--green); color:var(--green); }
  .comfort-pill.warn { border-color:var(--orange); color:var(--orange); }
  .comfort-pill.bad  { border-color:var(--red); color:var(--red); }
  .comfort-pill b { color:var(--text); }
</style>
</head>
<body>
<header>
  <div>
    <h1>🌡 Netatmo Daten-Viewer</h1>
    <div class="sub" id="fileInfo">Lade…</div>
  </div>
</header>
<nav class="app-tabs" aria-label="Hauptansichten">
  <button class="app-tab active" id="app-tab-live" aria-selected="true" onclick="switchAppView('live')">Live</button>
  <button class="app-tab" id="app-tab-data" aria-selected="false" onclick="switchAppView('data')">Daten</button>
  <button class="app-tab" id="app-tab-pc" aria-selected="false" onclick="switchAppView('pc')">Zeitraum-Vergleich</button>
</nav>
<section class="live-view" id="app-live" aria-label="Live-Karussell">
  <div class="live-controls">
    <label for="liveInterval">Intervall (Sekunden)</label>
    <input id="liveInterval" type="number" min="1" max="3600" step="1" value="15">
    <button type="button" onclick="applyLiveInterval()">Übernehmen</button>
    <button type="button" id="selectionToggle" aria-expanded="false" onclick="toggleLiveSelection()">Auswahl ▸</button>
    <button type="button" id="pauseButton" onclick="toggleLivePause()">⏸ Pause</button>
    <button type="button" id="fullscreenButton" onclick="toggleLiveFullscreen()">Vollbild</button>
    <span class="live-status" id="liveStatus" role="status" aria-live="polite">Wechsel alle 15 Sekunden</span>
    <span class="live-status" id="liveFeedStatus" role="status" aria-live="polite">Live-Daten: wird abgefragt …</span>
    <span class="live-status" id="liveDataStatus" role="status" aria-live="polite">Datenprüfung alle 60 Sekunden</span>
  </div>
  <div class="live-selection" id="liveSelection" hidden aria-label="Karussell-Inhalte wählen">
    <div class="live-selection-group" id="liveModuleChoices">
      <span class="live-selection-head"><span class="live-selection-label">Räume</span>
        <button type="button" class="live-bulk" data-bulk="liveModuleChoices" data-state="1">Alle</button>
        <button type="button" class="live-bulk" data-bulk="liveModuleChoices" data-state="0">Keine</button></span>
    </div>
    <div class="live-selection-group" id="livePageChoices">
      <span class="live-selection-head"><span class="live-selection-label">Seiten</span>
        <button type="button" class="live-bulk" data-bulk="livePageChoices" data-state="1">Alle</button>
        <button type="button" class="live-bulk" data-bulk="livePageChoices" data-state="0">Keine</button></span>
    </div>
  </div>
  <div class="live-stage" id="liveStage">
    <div class="live-track" id="liveTrack"></div>
  </div>
  <button type="button" class="live-exit-fs live-pause-fs" id="livePauseFs" aria-label="Karussell pausieren" onclick="toggleLivePause()">⏸</button>
  <button type="button" class="live-exit-fs" id="liveExitFs" aria-label="Vollbild beenden" onclick="toggleLiveFullscreen()">✕</button>
  <div class="live-nav" id="liveNav" aria-label="Karussell-Seiten"></div>
</section>
<section class="pc-view" id="app-pc" hidden aria-label="Zeitraum-Vergleich">
  <div class="pc-controls">
    <label>Messgröße <select id="pcSensor"></select></label>
    <label>Auflösung <select id="pcAgg">
      <option value="auto">Automatisch</option><option value="raw">Rohwerte</option>
      <option value="hourly">Stündlich</option><option value="daily">Täglich</option><option value="weekly">Wöchentlich</option>
    </select></label>
    <label><input type="checkbox" id="pcOverlay"> Zeiträume übereinanderlegen (Tag 1, 2, …)</label>
    <button type="button" id="pcAdd">+ Reihe hinzufügen</button>
  </div>
  <div class="pc-rows" id="pcRows"></div>
  <div class="pc-msg" id="pcMsg"></div>
  <div class="pc-chart-wrap"><canvas id="pcChart" aria-label="Vergleich der gewählten Zeiträume"></canvas></div>
  <div class="pc-table" id="pcTable"></div>
</section>
<div class="layout" id="app-data" hidden>
  <div class="sidebar">
    <h3>Zeitraum</h3>
    <div class="preset-row" id="presetRow">
      <button class="preset-btn" data-days="7" onclick="setPreset(7)">7T</button>
      <button class="preset-btn" data-days="30" onclick="setPreset(30)">30T</button>
      <button class="preset-btn" data-days="90" onclick="setPreset(90)">90T</button>
      <button class="preset-btn" data-days="365" onclick="setPreset(365)">1J</button>
      <button class="preset-btn" data-days="1825" onclick="setPreset(1825)">5J</button>
      <button class="preset-btn" data-days="0" onclick="setPreset(0)">Alles</button>
    </div>
    <div class="date-row"><label>Von</label><input type="date" id="dateFrom"></div>
    <div class="date-row"><label>Bis</label><input type="date" id="dateTo"></div>

    <h3>Module</h3>
    <div class="chips" id="moduleChips"></div>
    <div class="lock-panel" id="indoorLockPanel" style="display:none;">
      <div class="lock-row">
        <input type="password" id="indoorPwInput" placeholder="Passwort Innenraum" onkeydown="if(event.key==='Enter')unlockIndoor()">
        <button class="lock-btn" onclick="unlockIndoor()">🔒 Entsperren</button>
      </div>
      <div class="lock-msg" id="indoorLockMsg">Innenraum-Module (Schlafzimmer/Wohnzimmer/Zimmer) sind passwortgeschützt.</div>
    </div>

    <h3>Sensoren</h3>
    <div class="chips" id="sensorChips"></div>

    <h3>Aggregation</h3>
    <div class="agg-row">
      <button class="agg-btn active" data-mode="raw"    onclick="setAgg(this)">Roh</button>
      <button class="agg-btn" data-mode="hourly" onclick="setAgg(this)">Stündl.</button>
      <button class="agg-btn" data-mode="daily"  onclick="setAgg(this)">Tägl.</button>
    </div>
    <div class="agg-row">
      <button class="agg-btn" data-mode3="weekly"  onclick="setAgg(this)">Wöch.</button>
      <button class="agg-btn" data-mode="monthly" onclick="setAgg(this)">Monatl.</button>
      <button class="agg-btn" data-mode="yearly"  onclick="setAgg(this)">Jährl.</button>
    </div>

    <button class="btn-apply" onclick="applyFilters()">Aktualisieren</button>
    <button class="btn-reset" onclick="resetFilters()">Zurücksetzen</button>
  </div>

  <div class="main">
    <div class="tabs">
      <button class="tab active" data-view="charts"   onclick="switchView(this)">📈 Charts</button>
      <button class="tab"        data-view="records"  onclick="switchView(this)">🏆 Rekorde &amp; Tops</button>
      <button class="tab"        data-view="trends"   onclick="switchView(this)">📊 Trends</button>
      <button class="tab"        data-view="longterm" onclick="switchView(this)">📅 Langzeit</button>
      <button class="tab"        data-view="compare"  onclick="switchView(this)">🔄 Vergleich</button>
      <button class="tab"        data-view="climate"  onclick="switchView(this)">🌡️ Klimawandel</button>
      <button class="tab"        data-view="extremes" onclick="switchView(this)">⚡ Extreme</button>
      <button class="tab"        data-view="indoor"   onclick="switchView(this)">🏠 Innenraum</button>
    </div>
    <div id="view-charts"   class="view"><div id="chartsContainer"></div></div>
    <div id="view-records"  class="view hidden"><div id="recordsContainer"></div></div>
    <div id="view-trends"   class="view hidden"><div id="trendsContainer"></div></div>
    <div id="view-longterm" class="view hidden"><div id="longtermContainer"></div></div>
    <div id="view-compare"  class="view hidden"><div id="compareContainer"></div></div>
    <div id="view-climate"  class="view hidden"><div id="climateContainer"></div></div>
    <div id="view-extremes" class="view hidden"><div id="extremesContainer"></div></div>
    <div id="view-indoor"   class="view hidden"><div id="indoorContainer"></div></div>
  </div>
</div>

<script>
const PAYLOAD = __PAYLOAD__;
const DATA_VERSION = '__DATA_VERSION__';

let livePage = 0;
let liveIntervalMs = 15000;
let liveTimer = null;
let livePages = [];
let liveCharts = {};
const LIVE_DATA_CHECK_INTERVAL_MS = 60 * 1000;
const LIVE_SETTINGS_KEY = 'netatmo-live-carousel-v1';
const LIVE_ROOM_WINDOW_MS = 24 * 60 * 60 * 1000;
const LIVE_COMPARISON_PREFIX = 'Alle ausgewählten Räume · ';
const LIVE_PAGE_DEFS = [
  { key: 'temperature', label: 'Temperatur', title: 'Temperaturverlauf', short: 'T' },
  { key: 'co2', label: 'CO₂', title: 'CO₂ · Luftqualität', short: 'CO₂' },
  { key: 'humidity', label: 'Luftfeuchtigkeit', title: 'Relative Luftfeuchtigkeit', short: 'RH' },
  { key: 'analysis', label: 'Raumklima-Übersicht', title: 'Raumklima im Überblick', short: 'Klima' },
];

function isLiveRoomSensor(sensor) {
  return !/temp|temperatur|co.?2|humidity|hum|feucht|rain|regen|wind|gust|uv|solar|sunshine|battery|signal|outdoor|outside|aussen|außen/i.test(sensor);
}

function liveSensorLabel(sensor) {
  if (/^noise$/i.test(sensor)) return 'Geräusch';
  if (/^pressure$/i.test(sensor)) return 'Luftdruck';
  return sensor;
}

function loadLiveSettings() {
  const rooms = [...new Set([
    ...(PAYLOAD.locked_modules || []),
    ...PAYLOAD.modules.filter(module => /wohnzimmer|schlafzimmer|zimmer/i.test(module)),
  ])];
  const defaults = {
    rooms,
    pages: {
      overview: true,
      world: true,
      temperature: true,
      co2: true,
      humidity: true,
      analysis: true,
      heating: true,
      compare: [
        'temperature',
        'co2',
        'humidity',
        ...PAYLOAD.sensors.filter(isLiveRoomSensor).map(sensor => `sensor:${sensor}`),
      ],
      sensors: PAYLOAD.sensors.filter(isLiveRoomSensor),
    },
  };
  try {
    const saved = JSON.parse(localStorage.getItem(LIVE_SETTINGS_KEY) || 'null');
    if (!saved || !Array.isArray(saved.rooms) || !saved.pages) return defaults;
    return {
      rooms: saved.rooms.filter(room => rooms.includes(room)),
      pages: {
        ...defaults.pages,
        ...Object.fromEntries(Object.entries(saved.pages).filter(
          ([key]) => key !== 'sensors' && key !== 'compare')),
        compare: Array.isArray(saved.pages.compare)
          ? saved.pages.compare.filter(value =>
            typeof value === 'string' &&
            (value === 'temperature' || value === 'co2' || value === 'humidity' ||
            (value.startsWith('sensor:') &&
              PAYLOAD.sensors.includes(value.slice('sensor:'.length)) &&
              isLiveRoomSensor(value.slice('sensor:'.length)))))
          : defaults.pages.compare,
        sensors: Array.isArray(saved.pages.sensors)
          ? saved.pages.sensors.filter(sensor =>
            PAYLOAD.sensors.includes(sensor) && isLiveRoomSensor(sensor))
          : defaults.pages.sensors,
      },
    };
  } catch (error) {
    console.warn('Live-Karussell-Einstellungen konnten nicht geladen werden:', error);
    return defaults;
  }
}

let liveSettings = loadLiveSettings();

function saveLiveSettings() {
  try {
    localStorage.setItem(LIVE_SETTINGS_KEY, JSON.stringify(liveSettings));
  } catch (error) {
    console.warn('Live-Karussell-Einstellungen konnten nicht gespeichert werden:', error);
    document.getElementById('liveStatus').textContent =
      'Einstellungen konnten nicht dauerhaft gespeichert werden.';
  }
}

function updateLivePage() {
  const track = document.getElementById('liveTrack');
  track.style.transform = livePages.length
    ? `translateX(-${livePage * 100}%)` : 'translateX(0)';
  document.querySelectorAll('.live-dot').forEach((button, index) => {
    const active = index === livePage;
    button.classList.toggle('active', active);
    button.setAttribute('aria-pressed', String(active));
  });
}

function showLivePage(index) {
  const count = livePages.length;
  if (!count) return;
  const target = (index + count) % count;
  if (count > 1 && (index < 0 || index >= count)) {
    // Ende erreicht: sanft ausblenden, zur anderen Seite springen, einblenden
    const track = document.getElementById('liveTrack');
    clearTimeout(liveTimer);
    track.classList.add('fading');
    setTimeout(() => {
      track.classList.add('dragging');
      livePage = target;
      updateLivePage();
      void track.offsetWidth;
      track.classList.remove('dragging');
      requestAnimationFrame(() => track.classList.remove('fading'));
      scheduleLiveAdvance();
    }, 220);
    return;
  }
  livePage = target;
  updateLivePage();
  scheduleLiveAdvance();
}

let livePaused = false;
function updateLivePauseUi() {
  document.getElementById('pauseButton').textContent = livePaused ? '▶ Weiter' : '⏸ Pause';
  const fsButton = document.getElementById('livePauseFs');
  fsButton.textContent = livePaused ? '▶' : '⏸';
  fsButton.setAttribute('aria-label', livePaused ? 'Karussell fortsetzen' : 'Karussell pausieren');
  document.getElementById('liveStatus').textContent = livePaused
    ? `Pausiert · ${livePages.length} Karussellseiten (Wischen oder Weiter-Knopf)`
    : `${livePages.length} Karussellseiten · Wechsel alle ${liveIntervalMs / 1000} Sekunden`;
}
function toggleLivePause() {
  livePaused = !livePaused;
  updateLivePauseUi();
  scheduleLiveAdvance();
}

function scheduleLiveAdvance() {
  clearTimeout(liveTimer);
  if (livePaused || !livePages.length) return;
  liveTimer = setTimeout(() => showLivePage(livePage + 1), liveIntervalMs);
}

/* ── Live-Daten ohne Neuladen (live.json vom Branch "live", alle 30 s) ── */
const LIVE_POLL_MS = 30 * 1000;
let liveLockPassword = null;   // nur im Arbeitsspeicher, nach erfolgreichem Entsperren
let lastLiveJson = null, lastLiveStamp = 0, liveKeyCache = null, flatStale = false;

function liveFeedUrl() {
  const host = window.location.hostname;
  const owner = host.match(/^([^.]+)\.github\.io$/);
  const repo = window.location.pathname.split('/')[1];
  if (owner && repo) return `https://raw.githubusercontent.com/${owner[1]}/${repo}/live/live.json`;
  return new URL('live.json', document.baseURI).href;
}

function mergeLivePoints(sensor, module, points) {
  if (!PAYLOAD.sensors.includes(sensor) || !PAYLOAD.modules.includes(module)) return 0;
  PAYLOAD.data[sensor] = PAYLOAD.data[sensor] || {};
  const series = PAYLOAD.data[sensor][module] || (PAYLOAD.data[sensor][module] = []);
  let last = series.length ? series[series.length - 1][0] : 0;
  let added = 0;
  points.forEach(([ts, value]) => {
    if (ts > last) { series.push([ts, value]); last = ts; added += 1; }
  });
  return added;
}

/* ── Heizung (smarte Heizkörperventile) ── */
const HEAT = {};   // { Raum: { temperature:[[ts,v]], setpoint:[...], power:[...] } } – erst nach Entsperren gefüllt
const HEAT_RANGE_KEY = 'netatmo-heat-range';
const HEAT_RANGES = [['24h', '24 h'], ['today', 'Heute'], ['3d', '3 Tage'], ['7d', '7 Tage']];
let heatRange = (() => { try { return localStorage.getItem(HEAT_RANGE_KEY) || '24h'; } catch (e) { return '24h'; } })();

function mergeHeat(obj) {
  let added = 0;
  Object.entries(obj || {}).forEach(([room, series]) => {
    const target = HEAT[room] || (HEAT[room] = { temperature: [], setpoint: [], power: [] });
    ['temperature', 'setpoint', 'power'].forEach(key => {
      const incoming = series[key] || [];
      if (!incoming.length) return;
      const map = new Map(target[key]);
      const before = map.size;
      incoming.forEach(([ts, value]) => map.set(ts, value));
      added += map.size - before;
      target[key] = [...map.entries()].sort((a, b) => a[0] - b[0]);
    });
  });
  return added;
}

function heatRoomVisible(name) {
  const selectable = [...new Set([
    ...(PAYLOAD.locked_modules || []),
    ...PAYLOAD.modules.filter(module => /wohnzimmer|schlafzimmer|zimmer/i.test(module)),
  ])];
  return !selectable.includes(name) || liveSettings.rooms.includes(name);
}

function heatWindow(latest) {
  const day = 24 * 3600 * 1000;
  if (heatRange === 'today') {
    const start = new Date(); start.setHours(0, 0, 0, 0);
    return [start.getTime(), start.getTime() + day];
  }
  const span = heatRange === '3d' ? 3 * day : heatRange === '7d' ? 7 * day : day;
  return [latest - span, latest];
}

function heatBuckets(points, from, to, bucketMs) {
  const sums = new Map();
  points.forEach(([ts, value]) => {
    if (ts < from || ts > to) return;
    const key = Math.floor(ts / bucketMs) * bucketMs;
    const entry = sums.get(key) || [0, 0];
    entry[0] += value; entry[1] += 1;
    sums.set(key, entry);
  });
  return [...sums.entries()].sort((a, b) => a[0] - b[0])
    .map(([ts, [sum, count]]) => ({ x: ts + bucketMs / 2, y: sum / count }));
}

function heatingMarkup(page, index) {
  const ranges = HEAT_RANGES.map(([key, label]) =>
    `<button type="button" data-heat-range="${key}" class="${key === heatRange ? 'active' : ''}">${label}</button>`).join('');
  const locked = !!PAYLOAD.heating_enc;
  return `<section class="live-page-panel" data-heat-room="${escapeLiveHtml(page.module)}">
    <div class="live-page-head"><div><div class="live-room-kicker"></div><h2>Heizung</h2></div><div class="heat-range">${ranges}</div></div>
    <div class="heat-control" data-heat-control hidden>
      <span>Wunschtemperatur</span>
      <button type="button" data-heat-step="-0.5" aria-label="0,5 Grad kälter">−</button>
      <input type="text" inputmode="decimal" data-heat-target aria-label="Wunschtemperatur in °C" autocomplete="off">
      <button type="button" data-heat-step="0.5" aria-label="0,5 Grad wärmer">+</button>
      <span>°C</span>
      <span>für</span>
      <span class="heat-combo">
        <input type="text" inputmode="decimal" data-heat-hours value="${formatHeatHours(heatHours)}" aria-label="Gültigkeit in Stunden" autocomplete="off">
        <select data-heat-hours-pick aria-label="Gültigkeit auswählen"><option value="" hidden></option>${HEAT_HOUR_CHOICES.map(h =>
          `<option value="${h}">${h} h</option>`).join('')}</select>
      </span>
      <span>h</span>
      <button type="button" data-heat-send="manual">Setzen</button>
      <button type="button" data-heat-send="home">Zurück zum Zeitplan</button>
      <span data-heat-msg role="status" aria-live="polite"></span>
    </div>
    <div class="heat-stats">
      <div class="heat-stat" style="--c:#5b8def"><span class="label">Innen</span><span class="value" data-heat="temperature">—</span><span class="detail" data-heat-detail="temperature"></span></div>
      <div class="heat-stat" style="--c:#f26b6b"><span class="label">Soll</span><span class="value" data-heat="setpoint">—</span><span class="detail" data-heat-detail="setpoint"></span></div>
      <div class="heat-stat" style="--c:#c08a65"><span class="label">Heizleistung</span><span class="value" data-heat="power">—</span><span class="detail" data-heat-detail="power"></span></div>
      <div class="heat-stat" style="--c:#7fd8b8"><span class="label">Außen</span><span class="value" data-heat="outdoor">—</span><span class="detail" data-heat-detail="outdoor"></span></div>
      <div class="heat-stat" style="--c:#d8bd83"><span class="label">Ø Leistung</span><span class="value" data-heat="avg">—</span><span class="detail" data-heat-detail="avg"></span></div>
    </div>
    <div class="live-page-chart-wrap"><canvas id="live-chart-${index}" aria-label="${escapeLiveHtml(page.module)} Heizung Verlauf"></canvas>
      <div class="live-page-lock" data-live-lock>${locked
        ? '<div class="live-room-lock-row"><input type="password" autocomplete="current-password" placeholder="Innenraum-Passwort" data-live-password><button type="button" data-live-unlock>Entsperren</button></div><div class="live-room-lock-msg" data-live-lock-message role="status" aria-live="polite"></div>'
        : 'Keine Heizungsdaten im Export. Der Netatmo-Zugang braucht den Bereich „read_thermostat“.'}</div>
    </div>
    <div class="live-page-footer"><span data-live-updated></span><span>Temperatur °C · Heizleistung % (rechte Achse)</span></div>
  </section>`;
}

function updateHeatingSlide(slide, page) {
  const lock = slide.querySelector('[data-live-lock]');
  const data = HEAT[page.module];
  const has = data && (data.temperature.length || data.setpoint.length);
  lock.hidden = Boolean(has);
  const controlRow = slide.querySelector('[data-heat-control]');
  controlRow.hidden = !(has && heatControl?.rooms?.[page.module]);
  if (!controlRow.hidden) renderHeatTarget(controlRow, page.module);
  slide.querySelectorAll('[data-heat-range]').forEach(button =>
    button.classList.toggle('active', button.dataset.heatRange === heatRange));
  const idx = livePages.indexOf(page);
  if (!has) {
    if (liveCharts[idx]) { liveCharts[idx].destroy(); delete liveCharts[idx]; }
    slide.querySelector('[data-live-updated]').textContent =
      PAYLOAD.heating_enc ? 'Heizungsdaten gesperrt' : 'Keine Heizungsdaten verfügbar';
    return;
  }
  const last = series => series.length ? series[series.length - 1] : null;
  const lastTs = Math.max(...['temperature', 'setpoint', 'power'].map(k => last(data[k])?.[0] || 0));
  const [from, to] = heatWindow(lastTs);
  const view = series => series.filter(([ts]) => ts >= from && ts <= to);
  const outdoorModule = PAYLOAD.modules.find(m => liveRoomKey(m) === 'outdoor');
  const outdoorAll = outdoorModule ? getLiveRoomPoints(outdoorModule, 'temperature') : [];
  const temp = view(data.temperature), set = view(data.setpoint), out = view(outdoorAll);

  const fmt = (v, d = 1) => v.toLocaleString('de-DE', { maximumFractionDigits: d, minimumFractionDigits: d });
  const setText = (key, text, detail) => {
    slide.querySelector(`[data-heat="${key}"]`).innerHTML = text;
    slide.querySelector(`[data-heat-detail="${key}"]`).textContent = detail || '';
  };
  const current = heatCurrent(page.module);
  const t = last(data.temperature), sp = current ? [current.ts, current.setpoint] : last(data.setpoint), pw = last(data.power), ou = last(outdoorAll);
  setText('temperature', t ? `${fmt(t[1])}<small>°C</small>` : '—',
    t && sp ? (t[1] - sp[1] >= 0 ? `${fmt(t[1] - sp[1])} °C über Soll` : `${fmt(sp[1] - t[1])} °C unter Soll`) : '');
  setText('setpoint', sp ? `${fmt(sp[1])}<small>°C</small>` : '—', describeHeatStatus(current));
  setText('power', pw ? `${fmt(pw[1], 0)}<small>%</small>` : '—',
    pw ? (pw[1] > 0 ? 'Ventil heizt' : 'Ventil zu') : 'keine Angabe');
  setText('outdoor', ou ? `${fmt(ou[1])}<small>°C</small>` : '—', '');
  const power = view(data.power);
  if (power.length) {
    const avg = power.reduce((s, [, v]) => s + v, 0) / power.length;
    const active = power.filter(([, v]) => v > 0).length / power.length;
    setText('avg', `${fmt(avg, 0)}<small>%</small>`, `${fmt(active * 100, 0)} % der Zeit aktiv`);
  } else setText('avg', '—', '');
  slide.querySelector('[data-live-updated]').textContent = `Letzte Messung · ${formatLiveRoomTime(lastTs)}`;

  const bucket = heatRange === '7d' ? 3600e3 * 2 : heatRange === '3d' ? 3600e3 : 1800e3;
  const bars = heatBuckets(data.power, from, to, bucket);
  const temps = [...temp, ...out, ...set].map(([, v]) => v);
  const yMin = temps.length ? Math.floor(Math.min(...temps) - 1) : 0;
  const yMax = temps.length ? Math.ceil(Math.max(...temps) + 1) : 25;
  const point = ([x, y]) => ({ x, y });
  const datasets = [
    { type: 'bar', label: 'Heizleistung', data: bars, yAxisID: 'y2', order: 4,
      backgroundColor: 'rgba(192,138,101,.55)', borderWidth: 0, barThickness: 'flex', maxBarThickness: 28 },
    { type: 'line', label: 'Außentemperatur', data: out.map(point), yAxisID: 'y', order: 3,
      borderColor: '#7fd8b8', borderWidth: 2, pointRadius: 0, tension: .2 },
    { type: 'line', label: 'Soll', data: set.map(point), yAxisID: 'y', order: 2, stepped: 'before',
      borderColor: '#f26b6b', borderWidth: 1.6, pointRadius: 0 },
    { type: 'line', label: 'Innen', data: temp.map(point), yAxisID: 'y', order: 1,
      borderColor: '#5b8def', borderWidth: 3, pointRadius: 0, pointHitRadius: 12, tension: .25 },
  ];
  const config = {
    type: 'bar',
    data: { datasets },
    options: {
      animation: { duration: 350 }, maintainAspectRatio: false, normalized: true, parsing: false,
      interaction: { intersect: false, mode: 'index' },
      plugins: {
        legend: { labels: { color: '#91abc4', usePointStyle: true, boxWidth: 10, padding: 18 } },
        tooltip: {
          backgroundColor: '#10253b', borderColor: '#294763', borderWidth: 1,
          titleColor: '#b7d8ee', bodyColor: '#a9c9e8',
          callbacks: { label: c => ` ${c.dataset.label}: ${fmt(c.parsed.y, c.dataset.yAxisID === 'y2' ? 0 : 1)}${c.dataset.yAxisID === 'y2' ? ' %' : ' °C'}` },
        },
      },
      scales: {
        x: { type: 'time', min: from, max: to, grid: { color: 'rgba(101,139,173,.12)' },
          border: { color: '#294763' }, ticks: { color: '#7898b6', maxTicksLimit: 8, maxRotation: 0 } },
        y: { min: yMin, max: yMax, grid: { color: 'rgba(101,139,173,.12)' }, border: { color: '#294763' },
          ticks: { color: '#7898b6', callback: v => `${v} °C` } },
        y2: { position: 'right', min: 0, max: 100, grid: { drawOnChartArea: false }, border: { color: '#294763' },
          ticks: { color: '#7898b6', stepSize: 20, callback: v => `${v} %` } },
      },
    },
  };
  if (liveCharts[idx]) {
    liveCharts[idx].data = config.data;
    liveCharts[idx].options = config.options;
    liveCharts[idx].update();
  } else {
    liveCharts[idx] = new Chart(slide.querySelector('canvas').getContext('2d'), config);
  }
}

document.addEventListener('click', event => {
  const button = event.target.closest('[data-heat-range]');
  if (!button) return;
  heatRange = button.dataset.heatRange;
  try { localStorage.setItem(HEAT_RANGE_KEY, heatRange); } catch (e) { /* egal */ }
  refreshLiveRoomTemperature();
});

/* ── Solltemperatur setzen (Browser → Netatmo, Zugang kommt verschlüsselt aus live.json) ── */
const HEAT_SET_URL = 'https://api.netatmo.com/api/setroomthermpoint';
const HEAT_STATUS_URL = 'https://api.netatmo.com/api/homestatus';
const HEAT_HOUR_CHOICES = [1, 2, 3, 6, 8, 12, 24];
const HEAT_MODE_LABELS = { manual: 'Manuell', schedule: 'Zeitplan', home: 'Zeitplan',
  away: 'Abwesend', hg: 'Frostschutz', max: 'Maximal', off: 'Aus' };
let heatHours = 12;       // Gültigkeit einer gesetzten Temperatur
let heatControl = null;   // { token, expires, rooms } – nur im Arbeitsspeicher, nach Entsperren
const heatTargets = {};   // { Raum: { value, ts } } – gewählt, noch nicht gesendet
const heatStatus = {};    // { Raum: { setpoint, mode, end, ts } } – was laut Netatmo gerade gilt
let heatStatusEpoch = 0;  // verwirft Antworten, die vor dem letzten Senden angefragt wurden

function heatCurrent(room) {
  const status = heatStatus[room];
  return status && Date.now() - status.ts < 3 * 60 * 1000 ? status : null;
}

function formatHeatEnd(end) {
  const date = new Date(end * 1000);
  const day = date.toDateString() === new Date().toDateString() ? '' : 'morgen ';
  return `${day}${date.toLocaleTimeString('de-DE', { hour: '2-digit', minute: '2-digit' })} Uhr`;
}

function describeHeatStatus(status) {
  if (!status) return '';
  const label = HEAT_MODE_LABELS[status.mode] || status.mode || '';
  return status.mode === 'manual' && status.end ? `${label} bis ${formatHeatEnd(status.end)}` : label;
}

/* Übernimmt den Netatmo-Stand (er gewinnt immer); true, wenn sich etwas geändert hat. */
function applyHeatStatus(room, status) {
  const previous = heatStatus[room];
  const changed = !previous || ['setpoint', 'mode', 'end'].some(key => previous[key] !== status[key]);
  if (previous && changed) delete heatTargets[room];
  heatStatus[room] = status;
  const series = HEAT[room]?.setpoint;
  if (series?.length && series[series.length - 1][1] !== status.setpoint) {
    mergeHeat({ [room]: { setpoint: [[status.ts, status.setpoint]] } });
  }
  return changed;
}

/* Liest den aktuellen Stand direkt bei Netatmo (Änderungen aus der App, am Ventil, …). */
async function refreshHeatStatus() {
  if (!heatControl || document.hidden) return;
  const epoch = heatStatusEpoch;
  const entries = Object.entries(heatControl.rooms);
  let changed = false;
  try {
    await Promise.all([...new Set(entries.map(([, ids]) => ids.home_id))].map(async home => {
      const response = await fetch(`${HEAT_STATUS_URL}?home_id=${encodeURIComponent(home)}`,
        { cache: 'no-store', headers: { Authorization: `Bearer ${heatControl.token}` } });
      if (!response.ok) return;
      const rooms = (await response.json()).body?.home?.rooms || [];
      if (epoch !== heatStatusEpoch) return;
      entries.forEach(([name, ids]) => {
        const room = ids.home_id === home && rooms.find(item => item.id === ids.room_id);
        if (!room || room.therm_setpoint_temperature == null) return;
        changed = applyHeatStatus(name, {
          setpoint: room.therm_setpoint_temperature, mode: room.therm_setpoint_mode,
          end: room.therm_setpoint_end_time, ts: Date.now(),
        }) || changed;
      });
    }));
  } catch (error) { console.warn('Heizungsstatus nicht abrufbar:', error); }
  if (changed) refreshLiveRoomTemperature();
}

function heatTarget(room) {
  const chosen = heatTargets[room];
  if (chosen && Date.now() - chosen.ts < 10 * 60 * 1000) return chosen.value;
  const setpoints = HEAT[room]?.setpoint || [];
  const current = heatCurrent(room)?.setpoint
    ?? (setpoints.length ? setpoints[setpoints.length - 1][1] : 20);
  return Math.min(30, Math.max(7, Math.round(current * 2) / 2));
}

function formatHeatDegrees(value) {
  return `${value.toLocaleString('de-DE', { minimumFractionDigits: 1 })} °C`;
}

function formatHeatNumber(value) {
  return value.toLocaleString('de-DE', { minimumFractionDigits: 1 });
}

function formatHeatHours(value) {
  return value.toLocaleString('de-DE');
}

/* Liest eine eingetippte Zahl („21,5“ oder „21.5“); NaN, wenn es keine ist. */
function parseHeatInput(text) {
  const clean = text.trim().replace(',', '.');
  return clean ? Number(clean) : NaN;
}

/* Auf halbe Schritte runden und in die Grenzen setzen. */
function limitHeat(value, min, max) {
  return Math.min(max, Math.max(min, Math.round(value * 2) / 2));
}

function renderHeatTarget(container, room) {
  const input = container.querySelector('[data-heat-target]');
  if (input !== document.activeElement) input.value = formatHeatNumber(heatTarget(room));  // Tippen nicht stören
}

function setHeatHours(value) {
  heatHours = value;
  document.querySelectorAll('[data-heat-hours]').forEach(input => { input.value = formatHeatHours(value); });
}

async function sendHeat(panel, room, mode) {
  const message = panel.querySelector('[data-heat-msg]');
  const buttons = panel.querySelectorAll('[data-heat-send], [data-heat-step]');
  const value = heatTarget(room);
  const end = Math.floor(Date.now() / 1000) + heatHours * 3600;
  const post = () => {
    const body = new URLSearchParams({ ...heatControl.rooms[room], mode });
    if (mode === 'manual') { body.set('temp', value); body.set('endtime', end); }
    return fetch(HEAT_SET_URL, { method: 'POST', body,
      headers: { Authorization: `Bearer ${heatControl.token}` } });
  };
  buttons.forEach(button => { button.disabled = true; });
  message.textContent = 'Sende …';
  heatStatusEpoch += 1;
  try {
    if (heatControl.expires < Date.now()) await pollLiveFeed();
    let response = await post();
    if (response.status === 401 || response.status === 403) {
      const used = heatControl.token;
      await pollLiveFeed();   // Zugang wurde evtl. gerade erneuert
      if (heatControl.token !== used) response = await post();
    }
    if (!response.ok) {
      const error = (await response.json().catch(() => null))?.error;
      if (error?.code === 13 || /scope/i.test(error?.message || '')) {
        throw new Error('Der Netatmo-Token braucht den Bereich „write_thermostat“.');
      }
      throw new Error(error?.message || `HTTP ${response.status}`);
    }
    delete heatTargets[room];
    heatStatusEpoch += 1;
    if (mode === 'manual') applyHeatStatus(room, { setpoint: value, mode, end, ts: Date.now() });
    else delete heatStatus[room];
    message.textContent = '✅ Gesendet';
    setTimeout(() => { if (message.textContent === '✅ Gesendet') message.textContent = ''; }, 5000);
    refreshLiveRoomTemperature();
    setTimeout(refreshHeatStatus, 4000);   // Bestätigung von Netatmo holen
  } catch (error) {
    message.textContent = `❌ Nicht gesetzt: ${error.message}`;
  } finally {
    buttons.forEach(button => { button.disabled = false; });
  }
}

document.addEventListener('click', event => {
  const button = event.target.closest('[data-heat-step], [data-heat-send]');
  if (!button) return;
  const panel = button.closest('[data-heat-room]');
  const room = panel.dataset.heatRoom;
  if (!livePaused) toggleLivePause();   // sonst blättert das Karussell beim Einstellen weiter
  if (!heatControl?.rooms?.[room]) return;
  if (button.dataset.heatSend) { sendHeat(panel, room, button.dataset.heatSend); return; }
  const value = limitHeat(heatTarget(room) + Number(button.dataset.heatStep), 7, 30);
  heatTargets[room] = { value, ts: Date.now() };
  renderHeatTarget(panel, room);
});

/* Eintippen: gültige Werte sofort merken, beim Verlassen des Felds runden und begrenzen. */
document.addEventListener('input', event => {
  const field = event.target;
  if (field.matches('[data-heat-target]')) {
    const value = parseHeatInput(field.value);
    if (value >= 7 && value <= 30) {
      heatTargets[field.closest('[data-heat-room]').dataset.heatRoom] = { value: limitHeat(value, 7, 30), ts: Date.now() };
    }
  } else if (field.matches('[data-heat-hours]')) {
    const value = parseHeatInput(field.value);
    if (value >= 0.5 && value <= 72) heatHours = limitHeat(value, 0.5, 72);
  }
});
document.addEventListener('change', event => {
  const field = event.target;
  if (field.matches('[data-heat-target]')) {
    const room = field.closest('[data-heat-room]').dataset.heatRoom;
    const value = parseHeatInput(field.value);
    if (Number.isFinite(value)) heatTargets[room] = { value: limitHeat(value, 7, 30), ts: Date.now() };
    field.value = formatHeatNumber(heatTarget(room));
  } else if (field.matches('[data-heat-hours]')) {
    const value = parseHeatInput(field.value);
    setHeatHours(Number.isFinite(value) ? limitHeat(value, 0.5, 72) : heatHours);
  } else if (field.matches('[data-heat-hours-pick]')) {
    setHeatHours(Number(field.value));
    field.value = '';   // damit derselbe Eintrag erneut wählbar ist
  }
});
document.addEventListener('keydown', event => {
  if (event.key === 'Enter' && event.target.matches?.('.heat-control input')) event.target.blur();
});
document.addEventListener('focusin', event => {
  if (!event.target.closest('.heat-control')) return;
  if (!livePaused) toggleLivePause();
  if (event.target.matches('input')) event.target.select();   // direkt überschreiben
});
document.addEventListener('visibilitychange', () => {
  if (!document.hidden && heatControl) pollLiveFeed();   // z. B. zurück aus der Netatmo-App
});

async function decryptLiveEnc(enc) {
  if (!liveKeyCache || liveKeyCache.salt !== enc.salt || liveKeyCache.pw !== liveLockPassword) {
    liveKeyCache = {
      salt: enc.salt, pw: liveLockPassword,
      key: await deriveLockKey(liveLockPassword, enc.salt, enc.iterations),
    };
  }
  const key = liveKeyCache.key;
  const nonce = b64ToBytes(enc.nonce);
  const ciphertext = b64ToBytes(enc.ciphertext);
  const macMsg = new Uint8Array(nonce.length + ciphertext.length);
  macMsg.set(nonce, 0);
  macMsg.set(ciphertext, nonce.length);
  if (!bytesEqual(await hmacRaw(key, macMsg), b64ToBytes(enc.mac))) throw new Error('MAC');
  const plain = await hmacXorKeystream(key, nonce, ciphertext);
  return JSON.parse(new TextDecoder().decode(plain));
}

/* Fügt die Live-Punkte in PAYLOAD.data ein; gibt die Zahl neuer Punkte zurück. */
async function applyLive(json) {
  let added = 0;
  const merge = chart => Object.entries(chart || {}).forEach(([sensor, modules]) =>
    Object.entries(modules).forEach(([module, points]) => {
      added += mergeLivePoints(sensor, module, points);
    }));
  merge(json.data);
  if (json.heating_enc && liveLockPassword) {
    try { added += mergeHeat(await decryptLiveEnc(json.heating_enc)); }
    catch (error) { console.warn('Live-Heizungsdaten nicht entschlüsselbar:', error); }
  }
  if (json.control_enc && liveLockPassword) {
    try {
      const first = !heatControl;
      heatControl = await decryptLiveEnc(json.control_enc);
      if (first) {
        added += 1;            // Seite einmal neu zeichnen, damit die Regler erscheinen
        refreshHeatStatus();
      }
    } catch (error) { console.warn('Heizungssteuerung nicht entschlüsselbar:', error); }
  }
  if (json.locked_enc && liveLockPassword) {
    try { merge(await decryptLiveEnc(json.locked_enc)); }
    catch (error) { console.warn('Live-Innenraumdaten nicht entschlüsselbar:', error); }
  }
  return added;
}

function refreshAfterLiveData() {
  flatStale = true;
  refreshLiveRoomTemperature();
  if (!document.getElementById('app-data').hidden) {
    FLAT = buildFlat(); flatStale = false;
    renderCurrentView();
  }
  if (!document.getElementById('app-pc').hidden) pcRun();
}

async function pollLiveFeed() {
  const status = document.getElementById('liveFeedStatus');
  try {
    const url = new URL(liveFeedUrl());
    url.searchParams.set('t', String(Date.now()));
    const response = await fetch(url, { cache: 'no-store' });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    const json = await response.json();
    if (!json || typeof json.updated !== 'number') throw new Error('ungültige Datei');
    if (json.updated !== lastLiveStamp) {
      lastLiveJson = json;
      lastLiveStamp = json.updated;
      if (await applyLive(json)) refreshAfterLiveData();
    }
    status.textContent = `Live-Daten: Stand ${new Date(lastLiveStamp).toLocaleTimeString('de-DE',
      { hour: '2-digit', minute: '2-digit' })} · geprüft ${new Date().toLocaleTimeString('de-DE')}`;
  } catch (error) {
    status.textContent = `Live-Abruf fehlgeschlagen (${error.message}) – nächster Versuch in 30 s`;
  }
  refreshHeatStatus();
}

const LIVE_RESUME_KEY = 'netatmo-live-resume';
function saveLiveResume() {
  try {
    const page = livePages[livePage];
    sessionStorage.setItem(LIVE_RESUME_KEY, JSON.stringify({
      key: page ? livePageKey(page) : null,
      paused: livePaused,
      fullscreen: document.body.classList.contains('live-fullscreen'),
      ts: Date.now(),
    }));
  } catch (error) { /* egal */ }
}
function restoreLiveResume() {
  let saved = null;
  try {
    saved = JSON.parse(sessionStorage.getItem(LIVE_RESUME_KEY) || 'null');
    sessionStorage.removeItem(LIVE_RESUME_KEY);
  } catch (error) { return; }
  if (!saved || Date.now() - saved.ts > 5 * 60 * 1000) return;
  const index = livePages.findIndex(page => livePageKey(page) === saved.key);
  if (index >= 0) {
    const track = document.getElementById('liveTrack');
    track.classList.add('dragging');
    livePage = index;
    updateLivePage();
    void track.offsetWidth;
    track.classList.remove('dragging');
  }
  if (saved.paused) { livePaused = true; updateLivePauseUi(); scheduleLiveAdvance(); }
  if (saved.fullscreen) {
    // Ein Neuladen beendet das Vollbild; der Browser erlaubt es nur per Berührung wieder.
    document.getElementById('liveStatus').textContent = 'Seite aktualisiert – einmal tippen für Vollbild.';
    document.addEventListener('pointerup', () => toggleLiveFullscreen(), { once: true });
  }
}

async function checkForUpdatedData() {
  const status = document.getElementById('liveDataStatus');
  const versionUrl = new URL('data-version.json', document.baseURI);
  versionUrl.searchParams.set('_', String(Date.now()));
  try {
    const response = await fetch(versionUrl, { cache: 'no-store' });
    if (!response.ok) {
      throw new Error(`HTTP ${response.status}`);
    }
    const published = await response.json();
    if (typeof published.version !== 'string' || !published.version) {
      throw new Error('Ungültige Versionsdatei');
    }
    if (published.version !== DATA_VERSION) {
      if (livePaused) {
        status.textContent = 'Neue Daten verfügbar – Aktualisierung nach Ende der Pause.';
        return;
      }
      status.textContent = 'Neue Netatmo-Daten erkannt; Seite wird aktualisiert.';
      saveLiveResume();
      const refreshedUrl = new URL(window.location.href);
      refreshedUrl.searchParams.set('dataVersion', published.version);
      window.location.replace(refreshedUrl);
      return;
    }
    status.textContent = `Daten geprüft: ${new Date().toLocaleTimeString('de-DE')}`;
  } catch (error) {
    console.warn('Netatmo-Daten konnten nicht auf Aktualisierungen geprüft werden:', error);
    status.textContent = `Datenprüfung fehlgeschlagen: ${error.message}`;
  }
}

function livePageKey(page) {
  return `${page.module}|${page.type}|${page.metric || ''}|${page.sensor || ''}`;
}

function liveChoice(label, group, value, checked) {
  const wrapper = document.createElement('label');
  wrapper.className = 'live-choice';
  const input = document.createElement('input');
  input.type = 'checkbox';
  input.dataset.liveGroup = group;
  input.value = value;
  input.checked = checked;
  const text = document.createElement('span');
  text.textContent = label;
  wrapper.append(input, text);
  return wrapper;
}

function buildLiveSelectors() {
  const modules = document.getElementById('liveModuleChoices');
  const pages = document.getElementById('livePageChoices');
  modules.replaceChildren(modules.querySelector('.live-selection-head'));
  pages.replaceChildren(pages.querySelector('.live-selection-head'));
  const roomNames = [...new Set([
    ...(PAYLOAD.locked_modules || []),
    ...PAYLOAD.modules.filter(module => /wohnzimmer|schlafzimmer|zimmer/i.test(module)),
  ])].sort((a, b) => {
    const order = ['Wohnzimmer', 'Schlafzimmer', 'Zimmer'];
    return order.indexOf(a) - order.indexOf(b);
  });
  roomNames.forEach(room => {
    modules.appendChild(liveChoice(room, 'room', room, liveSettings.rooms.includes(room)));
  });
  LIVE_PAGE_DEFS.forEach(definition => {
    pages.appendChild(liveChoice(
      definition.label, 'page', definition.key, Boolean(liveSettings.pages[definition.key])));
  });
  [['overview', 'Übersicht'], ['world', 'Weltzeit'],
    ...(PAYLOAD.heating_rooms?.length ? [['heating', 'Heizung']] : [])].forEach(([key, label]) => {
    pages.appendChild(liveChoice(label, 'page', key, liveSettings.pages[key] !== false));
  });
  PAYLOAD.sensors.forEach(sensor => {
    if (!isLiveRoomSensor(sensor)) return;
    pages.appendChild(liveChoice(liveSensorLabel(sensor), 'sensor', sensor,
      liveSettings.pages.sensors.includes(sensor)));
  });
  LIVE_PAGE_DEFS.filter(definition => definition.key !== 'analysis').forEach(definition => {
    pages.appendChild(liveChoice(
      `${LIVE_COMPARISON_PREFIX}${definition.label}`,
      'compare',
      definition.key,
      liveSettings.pages.compare.includes(definition.key)));
  });
  PAYLOAD.sensors.filter(isLiveRoomSensor).forEach(sensor => {
    pages.appendChild(liveChoice(
      `${LIVE_COMPARISON_PREFIX}${liveSensorLabel(sensor)}`,
      'compare',
      `sensor:${sensor}`,
      liveSettings.pages.compare.includes(`sensor:${sensor}`)));
  });
  document.querySelectorAll('.live-choice input').forEach(input => {
    input.addEventListener('change', () => {
      if (input.dataset.liveGroup === 'room') {
        liveSettings.rooms = [...document.querySelectorAll(
          '.live-choice input[data-live-group="room"]:checked')].map(item => item.value);
      } else if (input.dataset.liveGroup === 'page') {
        liveSettings.pages[input.value] = input.checked;
      } else if (input.dataset.liveGroup === 'compare') {
        const selectedComparisons = new Set(liveSettings.pages.compare);
        if (input.checked) selectedComparisons.add(input.value);
        else selectedComparisons.delete(input.value);
        liveSettings.pages.compare = [...selectedComparisons];
      } else {
        const selectedSensors = new Set(liveSettings.pages.sensors);
        if (input.checked) selectedSensors.add(input.value);
        else selectedSensors.delete(input.value);
        liveSettings.pages.sensors = [...selectedSensors];
      }
      if (liveBulk) return;
      saveLiveSettings();
      renderLiveCarousel();
    });
  });
}

let liveBulk = false;
function setLiveGroup(groupId, checked) {
  liveBulk = true;
  document.querySelectorAll(`#${groupId} input`).forEach(input => {
    if (input.checked !== checked) {
      input.checked = checked;
      input.dispatchEvent(new Event('change'));
    }
  });
  liveBulk = false;
  saveLiveSettings();
  renderLiveCarousel();
}
document.addEventListener('click', event => {
  const button = event.target.closest('.live-bulk');
  if (button) setLiveGroup(button.dataset.bulk, button.dataset.state === '1');
});

const LIVE_SELECTION_KEY = 'netatmo-live-selection-open';
function applyLiveSelectionState(open) {
  document.getElementById('liveSelection').hidden = !open;
  const toggle = document.getElementById('selectionToggle');
  toggle.textContent = open ? 'Auswahl ▾' : 'Auswahl ▸';
  toggle.setAttribute('aria-expanded', String(open));
}
function toggleLiveSelection() {
  const open = document.getElementById('liveSelection').hidden;
  applyLiveSelectionState(open);
  try { localStorage.setItem(LIVE_SELECTION_KEY, open ? '1' : '0'); } catch (error) { /* egal */ }
}

function renderLiveCarousel() {
  const track = document.getElementById('liveTrack');
  const nav = document.getElementById('liveNav');
  const current = livePages[livePage];
  const currentKey = current && livePageKey(current);
  Object.values(liveCharts).forEach(chart => chart.destroy());
  liveCharts = {};
  track.replaceChildren();
  nav.replaceChildren();
  livePages = [];

  if (liveSettings.pages.overview !== false) {
    livePages.push({ module: 'Übersicht', type: 'overview', label: 'Übersicht' });
  }
  liveSettings.rooms.forEach(module => {
    const locked = PAYLOAD.locked_modules?.includes(module) &&
      !PAYLOAD.sensors.some(sensor => PAYLOAD.data[sensor]?.[module]?.length);
    LIVE_PAGE_DEFS.forEach(definition => {
      const hasData = definition.key === 'analysis'
        ? ['temperature', 'humidity', 'co2'].some(type =>
          getLiveRoomPoints(module, type).length)
        : getLiveRoomPoints(module, definition.key).length > 0;
      if (liveSettings.pages[definition.key] && (locked || hasData)) {
        livePages.push({ module, type: definition.key, label: definition.label });
      }
    });
    liveSettings.pages.sensors.forEach(sensor => {
      if (PAYLOAD.data[sensor]?.[module]?.length || locked) {
        livePages.push({ module, type: 'sensor', sensor, label: liveSensorLabel(sensor) });
      }
    });
  });
  if (liveSettings.pages.heating !== false) {
    (PAYLOAD.heating_rooms || []).filter(heatRoomVisible).forEach(room =>
      livePages.push({ module: room, type: 'heating', label: 'Heizung' }));
  }
  liveSettings.pages.compare.forEach(comparison => {
    const isSensor = comparison.startsWith('sensor:');
    const type = isSensor ? 'sensor' : 'compare';
    const sensor = isSensor ? comparison.slice('sensor:'.length) : null;
    const metric = isSensor ? 'sensor' : comparison;
    const hasData = liveSettings.rooms.some(module =>
      getLiveRoomPoints(module, metric, sensor).length > 0);
    const locked = liveSettings.rooms.some(module =>
      PAYLOAD.locked_modules?.includes(module) &&
      !PAYLOAD.sensors.some(name => PAYLOAD.data[name]?.[module]?.length));
    if (hasData || locked) {
      const definition = LIVE_PAGE_DEFS.find(item => item.key === comparison);
      const label = isSensor
        ? `${LIVE_COMPARISON_PREFIX}${liveSensorLabel(sensor)}`
        : `${LIVE_COMPARISON_PREFIX}${definition.label}`;
      livePages.push({ module: 'Alle Räume', type, metric, sensor, label });
    }
  });

  if (liveSettings.pages.world !== false) {
    livePages.push({ module: 'Weltzeit', type: 'world', label: 'Weltzeit' });
  }

  if (!livePages.length) {
    const empty = document.createElement('div');
    empty.className = 'live-slide';
    empty.textContent = 'Bitte mindestens einen Raum und eine Seite auswählen.';
    track.appendChild(empty);
    document.getElementById('liveStatus').textContent =
      'Keine Karussellseiten ausgewählt.';
    clearTimeout(liveTimer);
    return;
  }

  livePages.forEach((page, index) => {
    const slide = document.createElement('article');
    slide.id = `live-slide-${index}`;
    slide.className = `live-slide ${page.type === 'temperature' ? 'live-room-slide' : 'live-page-slide'}`;
    const roomColorValue = liveRoomColor(page.module);
    if (roomColorValue) {
      slide.dataset.room = page.module;
      slide.style.setProperty('--room', roomColorValue);
    }
    slide.setAttribute('aria-label', `${page.module} · ${page.label}`);
    slide.dataset.module = page.module;
    slide.dataset.type = page.type;
    if (page.sensor) slide.dataset.sensor = page.sensor;
    slide.innerHTML = liveSlideMarkup(page, index);
    const kicker = slide.querySelector('.live-room-kicker');
    if (kicker && roomColorValue) kicker.innerHTML = liveRoomBadge(page.module);
    if (roomColorValue) {
      const panel = slide.querySelector('.live-page-panel');
      if (panel) panel.insertAdjacentHTML('afterbegin',
        `<div class="room-watermark" aria-hidden="true">${liveRoomIcon(page.module)}</div>`);
    }
    const unlockButton = slide.querySelector('[data-live-unlock]');
    if (unlockButton) {
      unlockButton.addEventListener('click', () => unlockIndoor(
        unlockButton.closest('[data-live-lock]').querySelector('[data-live-password]').id,
        unlockButton.closest('[data-live-lock]').querySelector('[data-live-lock-message]').id));
      const password = slide.querySelector('[data-live-password]');
      const message = slide.querySelector('[data-live-lock-message]');
      password.id = `live-password-${index}`;
      message.id = `live-lock-message-${index}`;
      password.addEventListener('keydown', event => {
        if (event.key === 'Enter') unlockButton.click();
      });
    }
    if (page.type === 'world') attachWorldHandlers(slide);
    track.appendChild(slide);

    const button = document.createElement('button');
    button.className = `live-dot${index === 0 ? ' active' : ''}`;
    button.type = 'button';
    button.setAttribute('aria-label', `${page.module} · ${page.label}`);
    button.setAttribute('aria-pressed', String(index === 0));
    const pageShort = page.type === 'overview' ? 'Übersicht'
      : page.type === 'world' ? 'Weltzeit'
        : page.type === 'heating' ? 'Heizung'
        : LIVE_PAGE_DEFS.find(definition => definition.key === page.type)?.short ||
          (page.type === 'compare' ? page.label.replace(LIVE_COMPARISON_PREFIX, '')
            : page.sensor === 'Noise' ? 'dB'
              : page.sensor === 'Pressure' ? 'hPa' : liveSensorLabel(page.sensor));
    const navColor = liveRoomColor(page.module);
    if (navColor) button.style.setProperty('--room', navColor);
    const navIcon = document.createElement('span');
    navIcon.className = 'ic';
    navIcon.innerHTML = liveRoomIcon(page.module);
    const navText = document.createElement('span');
    navText.textContent = pageShort;
    button.append(navIcon, navText);
    button.addEventListener('click', () => showLivePage(index));
    nav.appendChild(button);
  });
  const restoredIndex = currentKey
    ? livePages.findIndex(page => livePageKey(page) === currentKey)
    : -1;
  livePage = restoredIndex >= 0 ? restoredIndex : Math.min(livePage, livePages.length - 1);
  updateLivePage();
  refreshLiveRoomTemperature();
  tickLive();
  scheduleLiveAdvance();
  updateLivePauseUi();
}

function escapeLiveHtml(value) {
  return String(value).replace(/[&<>"']/g, character => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;',
  })[character]);
}

function liveSlideMarkup(page, index) {
  if (page.type === 'overview') return overviewMarkup();
  if (page.type === 'world') return worldMarkup();
  if (page.type === 'heating') return heatingMarkup(page, index);
  const comparison = page.type === 'compare' ||
    (page.type === 'sensor' && page.module === 'Alle Räume');
  const title = comparison ? escapeLiveHtml(page.label.replace(LIVE_COMPARISON_PREFIX, ''))
    : page.type === 'sensor' ? escapeLiveHtml(liveSensorLabel(page.sensor))
      : LIVE_PAGE_DEFS.find(definition => definition.key === page.type).title;
  const kicker = `<div class="live-room-kicker"></div><h2>${title}</h2>`;
  const chartId = `live-chart-${index}`;
  if (page.type === 'analysis') {
    return `<section class="live-page-panel">
      <div class="live-page-head"><div>${kicker}</div><span class="live-room-footer">Orientierungswerte · keine medizinische Bewertung</span></div>
      <div class="live-analysis-grid">
        <div class="live-analysis-card"><span class="label">Temperatur</span><span class="value" data-metric="temperature">—</span><span class="detail" data-detail="temperature"></span></div>
        <div class="live-analysis-card"><span class="label">Luftfeuchtigkeit</span><span class="value" data-metric="humidity">—</span><span class="detail" data-detail="humidity"></span></div>
        <div class="live-analysis-card"><span class="label">CO₂</span><span class="value" data-metric="co2">—</span><span class="detail" data-detail="co2"></span></div>
        <div class="live-analysis-card index"><span class="label">Raumklima-Index</span><span class="value" data-metric="score">— / 100</span><div class="live-index-meter"><span data-metric="meter"></span></div><span class="detail" data-detail="score"></span></div>
        <div class="live-analysis-summary" data-metric="summary">Innenraumdaten entsperren, um die Übersicht anzuzeigen.</div>
      </div>
      <div class="live-page-footer"><span data-metric="updated"></span><span>Index aus Temperatur, Feuchte und CO₂</span></div>
      <div class="live-page-lock" data-live-lock>Bitte zuerst auf einer Temperaturseite die Innenraumdaten entsperren.</div>
    </section>`;
  }
  if (comparison) {
    const unit = page.metric === 'temperature' ? '°C'
      : page.metric === 'co2' ? 'ppm'
        : page.metric === 'humidity' ? '%' : escapeLiveHtml(PAYLOAD.units[page.sensor] || '');
    return `<section class="live-page-panel">
      <div class="live-page-head"><div>${kicker}</div><span class="live-room-footer">${page.metric === 'temperature' ? '<button type="button" class="live-co2-toggle" data-co2-toggle>CO₂ einblenden</button> ' : ''}Aktuelle Werte je ausgewähltem Raum</span></div>
      <div class="live-comparison-values" data-comparison-values></div>
      <div class="live-page-chart-wrap"><canvas id="${chartId}" aria-label="${title} aller ausgewählten Räume"></canvas></div>
      <div class="live-page-footer"><span data-live-updated></span><span>${unit} · Verlauf der letzten 24 Stunden</span></div>
      <div class="live-page-lock" data-live-lock>Bitte zuerst die Innenraumdaten entsperren.</div>
    </section>`;
  }
  const unit = page.type === 'temperature' ? '°C'
    : page.type === 'co2' ? 'ppm'
      : page.type === 'humidity' ? '%' : escapeLiveHtml(PAYLOAD.units[page.sensor] || '');
  const passwordForm = page.type === 'temperature'
    ? `<div class="live-room-lock-row"><input type="password" autocomplete="current-password" placeholder="Innenraum-Passwort" data-live-password><button type="button" data-live-unlock>Entsperren</button></div><div class="live-room-lock-msg" data-live-lock-message role="status" aria-live="polite"></div>`
    : '';
  return `<section class="live-page-panel">
    <div class="live-page-head"><div>${kicker}</div><div class="live-page-value"><span data-live-value>—</span><small>${unit}</small></div></div>
    <div class="live-page-chart-wrap"><canvas id="${chartId}" aria-label="${page.module} ${title} Verlauf"></canvas>
      <div class="live-page-lock" data-live-lock>${passwordForm || 'Bitte zuerst auf einer Temperaturseite die Innenraumdaten entsperren.'}</div>
    </div>
    <div class="live-page-footer"><span data-live-updated></span><span data-live-guidance></span></div>
  </section>`;
}


/* ── Raum-Grafiken & Farben ── */
const LIVE_ROOM_STYLES = {
  wohnzimmer: { color: '#e0a458', icon: '<svg viewBox="0 0 48 48"><path d="M9 21v-6a5 5 0 0 1 5-5h20a5 5 0 0 1 5 5v6"/><path d="M4 27a4 4 0 0 1 8 0v3h24v-3a4 4 0 0 1 8 0v10H4z"/><path d="M10 37v4M38 37v4"/></svg>' },
  schlafzimmer: { color: '#a393ea', icon: '<svg viewBox="0 0 48 48"><path d="M5 38V10M5 31h38v7M43 31v-6a6 6 0 0 0-6-6H21v12"/><circle cx="13" cy="24" r="4"/></svg>' },
  zimmer: { color: '#5fc9a5', icon: '<svg viewBox="0 0 48 48"><rect x="7" y="9" width="34" height="22" rx="2.5"/><path d="M17 41h14M24 31v10"/></svg>' },
  outdoor: { color: '#7cc7ee', icon: '<svg viewBox="0 0 48 48"><circle cx="17" cy="16" r="6"/><path d="M17 4v3M5 16h3M8.5 7.5l2 2M25.5 7.5l-2 2"/><path d="M16 41h20a7 7 0 0 0 0-14 10 10 0 0 0-19 3 5.5 5.5 0 0 0-1 11z"/></svg>' },
  alle: { color: '#78bce4', icon: '<svg viewBox="0 0 48 48"><path d="M5 24 24 8l19 16M11 20v21h26V20M20 41V29h8v12"/></svg>' },
  overview: { color: null, icon: '<svg viewBox="0 0 48 48"><rect x="6" y="6" width="16" height="16" rx="3"/><rect x="26" y="6" width="16" height="10" rx="3"/><rect x="6" y="26" width="16" height="10" rx="3"/><rect x="26" y="20" width="16" height="22" rx="3"/></svg>' },
  world: { color: null, icon: '<svg viewBox="0 0 48 48"><circle cx="24" cy="24" r="18"/><path d="M6 24h36M24 6c-10 10-10 26 0 36M24 6c10 10 10 26 0 36"/></svg>' },
};

function liveRoomKey(name) {
  const n = String(name || '').toLocaleLowerCase('de-DE');
  if (n === 'übersicht') return 'overview';
  if (n === 'weltzeit') return 'world';
  if (n === 'alle räume') return 'alle';
  if (/wohnzimmer/.test(n)) return 'wohnzimmer';
  if (/schlafzimmer/.test(n)) return 'schlafzimmer';
  if (/outdoor|outside|au[ßs]en|drau[ßs]en|garten|balkon|terrasse/.test(n)) return 'outdoor';
  return 'zimmer';
}
function liveRoomColor(name) { return LIVE_ROOM_STYLES[liveRoomKey(name)].color; }
function liveRoomIcon(name) { return LIVE_ROOM_STYLES[liveRoomKey(name)].icon; }
function liveRoomBadge(name) {
  return `<span class="room-badge"><span class="ic">${liveRoomIcon(name)}</span><span class="nm">${escapeLiveHtml(name)}</span></span>`;
}

/* ── Zeit, Sonne, Mond ── */
const HOME_TZ = 'Europe/Berlin';
const HOME_LAT = 47.6167, HOME_LON = 7.6667;   // Lörrach
const tzFormatters = {};
function zonedParts(date, tz) {
  if (!tzFormatters[tz]) {
    tzFormatters[tz] = new Intl.DateTimeFormat('en-US', {
      timeZone: tz, hourCycle: 'h23', year: 'numeric', month: 'numeric', day: 'numeric',
      hour: 'numeric', minute: 'numeric', second: 'numeric',
    });
  }
  const out = {};
  tzFormatters[tz].formatToParts(date).forEach(part => { out[part.type] = part.value; });
  return {
    year: +out.year, month: +out.month, day: +out.day,
    hour: +out.hour % 24, minute: +out.minute, second: +out.second,
  };
}
function tzOffsetMinutes(date, tz) {
  const q = zonedParts(date, tz);
  return Math.round((Date.UTC(q.year, q.month - 1, q.day, q.hour, q.minute, q.second) -
    Math.floor(date.getTime() / 1000) * 1000) / 60000);
}
const pad2 = n => String(n).padStart(2, '0');

function isoWeek(y, m, d) {
  const date = new Date(Date.UTC(y, m - 1, d));
  const dayNum = date.getUTCDay() || 7;
  date.setUTCDate(date.getUTCDate() + 4 - dayNum);
  const yearStart = Date.UTC(date.getUTCFullYear(), 0, 1);
  return Math.ceil(((date - yearStart) / 86400000 + 1) / 7);
}
function dayOfYear(y, m, d) {
  return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(y, 0, 1)) / 86400000) + 1;
}

function sunTimes(y, m, d, lat, lon) {
  const rad = Math.PI / 180;
  const jd = Date.UTC(y, m - 1, d, 12) / 86400000 + 2440587.5;
  const n = Math.round(jd - 2451545.0 + 0.0008);
  const jStar = n - lon / 360;
  const M = (357.5291 + 0.98560028 * jStar) % 360;
  const C = 1.9148 * Math.sin(M * rad) + 0.02 * Math.sin(2 * M * rad) + 0.0003 * Math.sin(3 * M * rad);
  const lambda = (M + C + 180 + 102.9372) % 360;
  const jTransit = 2451545.0 + jStar + 0.0053 * Math.sin(M * rad) - 0.0069 * Math.sin(2 * lambda * rad);
  const sinDec = Math.sin(lambda * rad) * Math.sin(23.4397 * rad);
  const cosDec = Math.cos(Math.asin(sinDec));
  const cosH = (Math.sin(-0.833 * rad) - Math.sin(lat * rad) * sinDec) / (Math.cos(lat * rad) * cosDec);
  if (cosH > 1 || cosH < -1) return null;
  const w = Math.acos(cosH) / rad;
  const toDate = j => new Date((j - 2440587.5) * 86400000);
  return { rise: toDate(jTransit - w / 360), set: toDate(jTransit + w / 360) };
}

const MOON_SYNODIC = 29.530588853;
function moonInfo(date) {
  const jd = date.getTime() / 86400000 + 2440587.5;
  let age = (jd - 2451550.1) % MOON_SYNODIC;
  if (age < 0) age += MOON_SYNODIC;
  const p = age / MOON_SYNODIC;
  const illum = (1 - Math.cos(2 * Math.PI * p)) / 2;
  const names = [
    [1.85, 'Neumond'], [5.54, 'Zunehmende Sichel'], [9.22, 'Erstes Viertel'],
    [12.91, 'Zunehmender Mond'], [16.61, 'Vollmond'], [20.30, 'Abnehmender Mond'],
    [23.99, 'Letztes Viertel'], [27.68, 'Abnehmende Sichel'], [99, 'Neumond'],
  ];
  const name = names.find(([limit]) => age < limit)[1];
  const k = Math.cos(2 * Math.PI * p);
  const rx = (40 * Math.abs(k)).toFixed(2);
  const waxing = p < 0.5;
  const outer = waxing ? 'M50 10 A40 40 0 0 1 50 90' : 'M50 10 A40 40 0 0 0 50 90';
  const sweep = waxing ? (k > 0 ? 0 : 1) : (k > 0 ? 1 : 0);
  const lit = `${outer} A${rx} 40 0 0 ${sweep} 50 10 Z`;
  return { age, illum, name, lit };
}

function overviewMarkup() {
  return `<section class="live-page-panel ov-panel">
    <div class="ov-top">
      <div class="ov-card">
        <div class="ov-time"><span data-ov="hm">--:--</span><small data-ov="s">--</small></div>
        <div class="ov-weekday" data-ov="weekday"></div>
        <div class="ov-date" data-ov="date"></div>
        <div class="ov-chips">
          <span class="ov-chip">KW <b data-ov="kw"></b></span>
          <span class="ov-chip">Tag <b data-ov="doy"></b> von <span data-ov="diy"></span></span>
        </div>
      </div>
      <div class="ov-card">
        <div class="ov-card-title">Sonne · Lörrach</div>
        <svg class="ov-sun-svg" viewBox="0 0 200 90" aria-hidden="true">
          <line x1="0" y1="80" x2="200" y2="80" stroke="#355777" stroke-width="2"/>
          <path d="M10 80 Q100 -40 190 80" fill="none" stroke="#4a6d8c" stroke-width="2" stroke-dasharray="4 4"/>
          <circle data-ov="sundot" cx="10" cy="80" r="8" fill="#f2c14e" visibility="hidden"/>
        </svg>
        <div class="ov-rows">
          <span>↑ Aufgang</span><b data-ov="rise">—</b>
          <span>↓ Untergang</span><b data-ov="set">—</b>
          <span>Tageslänge</span><b data-ov="len">—</b>
        </div>
      </div>
      <div class="ov-card">
        <div class="ov-card-title">Mondphase</div>
        <div class="ov-moon-row">
          <svg class="ov-moon-svg" viewBox="0 0 100 100" aria-hidden="true">
            <circle cx="50" cy="50" r="40" fill="#16243a" stroke="#355777" stroke-width="2"/>
            <path data-ov="moonlit" d="" fill="#ebe5c9"/>
          </svg>
          <div><div class="ov-moon-name" data-ov="moonname"></div><div class="ov-moon-sub" data-ov="moonsub"></div></div>
        </div>
      </div>
    </div>
    <div class="ov-rooms" data-ov="rooms"></div>
  </section>`;
}

function liveLatest(module, type) {
  const pts = getLiveRoomPoints(module, type);
  return pts.length ? pts[pts.length - 1] : null;
}
function fmtNum(v, digits) {
  return Number(v).toLocaleString('de-DE', { minimumFractionDigits: digits, maximumFractionDigits: digits });
}

function updateOverviewValues(slide) {
  const box = slide.querySelector('[data-ov="rooms"]');
  if (!box) return;
  const order = ['Wohnzimmer', 'Schlafzimmer', 'Zimmer'];
  const rooms = [...liveSettings.rooms].sort((a, b) => order.indexOf(a) - order.indexOf(b));
  const outdoor = PAYLOAD.modules.find(m => liveRoomKey(m) === 'outdoor');
  const tiles = [];
  const roomTile = name => {
    const t = liveLatest(name, 'temperature');
    const h = liveLatest(name, 'humidity');
    const c = liveLatest(name, 'co2');
    const color = liveRoomColor(name);
    let body;
    if (!t && !h && !c) {
      body = `<div class="ov-room-lock">${PAYLOAD.locked_modules?.includes(name) ? '🔒 gesperrt' : 'keine Daten'}</div>`;
    } else {
      const cls = c ? (c[1] < 800 ? 'ok' : c[1] < 1000 ? 'warn' : 'bad') : '';
      body = `<div class="ov-room-temp">${t ? fmtNum(t[1], 1) : '—'}<small>°C</small></div>
        <div class="ov-room-sub">
          ${h ? `<span>💧 <b>${fmtNum(h[1], 0)}</b> %</span>` : ''}
          ${c ? `<span class="${cls}">CO₂ <b>${fmtNum(c[1], 0)}</b> ppm</span>` : ''}
        </div>`;
    }
    return `<div class="ov-room" style="--room:${color}"><div class="ov-room-head"><span class="ic">${liveRoomIcon(name)}</span>${escapeLiveHtml(name)}</div>${body}</div>`;
  };
  rooms.forEach(name => tiles.push(roomTile(name)));
  if (outdoor) {
    const pressureSensor = PAYLOAD.sensors.find(s => /pressure|druck/i.test(s));
    let pr = null;
    if (pressureSensor) {
      for (const mod of Object.keys(PAYLOAD.data[pressureSensor] || {})) {
        const pts = PAYLOAD.data[pressureSensor][mod];
        if (pts?.length) { pr = pts[pts.length - 1]; break; }
      }
    }
    const t = liveLatest(outdoor, 'temperature');
    const h = liveLatest(outdoor, 'humidity');
    tiles.push(`<div class="ov-room" style="--room:${liveRoomColor(outdoor)}"><div class="ov-room-head"><span class="ic">${liveRoomIcon(outdoor)}</span>Außen</div>
      <div class="ov-room-temp">${t ? fmtNum(t[1], 1) : '—'}<small>°C</small></div>
      <div class="ov-room-sub">${h ? `<span>💧 <b>${fmtNum(h[1], 0)}</b> %</span>` : ''}${pr ? `<span>⏲ <b>${fmtNum(pr[1], 0)}</b> hPa</span>` : ''}</div></div>`);
  }
  box.innerHTML = tiles.join('');
}

const WEEKDAYS = ['Sonntag', 'Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag'];
const MONTHS = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];
let lastAstroMinute = -1;

function updateOverviewAstro(slide, force) {
  const now = new Date();
  const q = zonedParts(now, HOME_TZ);
  if (!force && q.minute === lastAstroMinute) return;
  lastAstroMinute = q.minute;
  const set = (key, text) => { const el = slide.querySelector(`[data-ov="${key}"]`); if (el) el.textContent = text; };
  const wd = new Date(Date.UTC(q.year, q.month - 1, q.day)).getUTCDay();
  set('weekday', WEEKDAYS[wd]);
  set('date', `${q.day}. ${MONTHS[q.month - 1]} ${q.year}`);
  set('kw', isoWeek(q.year, q.month, q.day));
  set('doy', dayOfYear(q.year, q.month, q.day));
  const leap = (q.year % 4 === 0 && q.year % 100 !== 0) || q.year % 400 === 0;
  set('diy', leap ? 366 : 365);
  const fmtTime = date => date.toLocaleTimeString('de-DE', { timeZone: HOME_TZ, hour: '2-digit', minute: '2-digit' });
  const sun = sunTimes(q.year, q.month, q.day, HOME_LAT, HOME_LON);
  const dot = slide.querySelector('[data-ov="sundot"]');
  if (sun) {
    set('rise', fmtTime(sun.rise) + ' Uhr');
    set('set', fmtTime(sun.set) + ' Uhr');
    const mins = Math.round((sun.set - sun.rise) / 60000);
    set('len', `${Math.floor(mins / 60)} Std ${pad2(mins % 60)} Min`);
    const t = (now - sun.rise) / (sun.set - sun.rise);
    if (dot) {
      if (t >= 0 && t <= 1) {
        const u = 1 - t;
        dot.setAttribute('cx', (u * u * 10 + 2 * u * t * 100 + t * t * 190).toFixed(1));
        dot.setAttribute('cy', (u * u * 80 + 2 * u * t * -40 + t * t * 80).toFixed(1));
        dot.setAttribute('visibility', 'visible');
      } else dot.setAttribute('visibility', 'hidden');
    }
  } else {
    set('rise', '—'); set('set', '—'); set('len', '—');
  }
  const moon = moonInfo(now);
  set('moonname', moon.name);
  set('moonsub', `Beleuchtet ${Math.round(moon.illum * 100)} % · Alter ${fmtNum(moon.age, 1)} Tage`);
  const lit = slide.querySelector('[data-ov="moonlit"]');
  if (lit) lit.setAttribute('d', moon.lit);
}

/* ── Weltzeit ── */
const WORLD_CITIES = [
  ['Lörrach', 'Europe/Berlin', true], ['Berlin', 'Europe/Berlin'], ['London', 'Europe/London'],
  ['Paris', 'Europe/Paris'], ['Rom', 'Europe/Rome'], ['Jerusalem', 'Asia/Jerusalem'],
  ['Kairo', 'Africa/Cairo'], ['Moskau', 'Europe/Moscow'], ['Neu-Delhi', 'Asia/Kolkata'],
  ['Peking', 'Asia/Shanghai'], ['Tokio', 'Asia/Tokyo'], ['Canberra', 'Australia/Sydney'],
  ['Brasília', 'America/Sao_Paulo'], ['Washington D.C.', 'America/New_York'],
  ['Indianapolis', 'America/Indiana/Indianapolis'], ['San Francisco', 'America/Los_Angeles'],
];

const WORLD_HIDDEN_KEY = 'netatmo-live-world-hidden';
const WORLD_VIEW_KEY = 'netatmo-live-world-view';
const WORLD_LON = {
  'Lörrach': 7.66, 'Berlin': 13.4, 'London': -0.13, 'Paris': 2.35, 'Rom': 12.5, 'Jerusalem': 35.2,
  'Kairo': 31.24, 'Moskau': 37.62, 'Neu-Delhi': 77.2, 'Peking': 116.4, 'Tokio': 139.7,
  'Canberra': 149.13, 'Brasília': -47.9, 'Washington D.C.': -77.04, 'Indianapolis': -86.16,
  'San Francisco': -122.42,
};
function loadWorldHidden() {
  try {
    const saved = JSON.parse(localStorage.getItem(WORLD_HIDDEN_KEY) || '[]');
    return Array.isArray(saved) ? saved.filter(name => WORLD_CITIES.some(c => c[0] === name)) : [];
  } catch (error) { return []; }
}
let worldHidden = loadWorldHidden();
let worldView = (() => {
  try { return localStorage.getItem(WORLD_VIEW_KEY) === 'cards' ? 'cards' : 'curve'; }
  catch (error) { return 'curve'; }
})();
const WORLD_ORDER_KEY = 'netatmo-live-world-order';
let worldOrder = (() => {
  try {
    const saved = JSON.parse(localStorage.getItem(WORLD_ORDER_KEY) || 'null');
    return Array.isArray(saved) ? saved : null;
  } catch (error) { return null; }
})();
function saveWorldOrder() {
  try {
    if (worldOrder) localStorage.setItem(WORLD_ORDER_KEY, JSON.stringify(worldOrder));
    else localStorage.removeItem(WORLD_ORDER_KEY);
  } catch (error) { /* egal */ }
}
/* Standard: nach Zeitzone von West nach Ost (Uhrzeit steigt von Karte zu Karte); sonst eigene Reihenfolge */
function worldSorted(visible) {
  const now = new Date();
  if (worldOrder) {
    const rank = entry => { const k = worldOrder.indexOf(entry[0][0]); return k < 0 ? 999 : k; };
    return [...visible].sort((a, b) => rank(a) - rank(b) || a[1] - b[1]);
  }
  return [...visible].sort((a, b) =>
    tzOffsetMinutes(now, a[0][1]) - tzOffsetMinutes(now, b[0][1]) ||
    (b[0][2] ? 1 : 0) - (a[0][2] ? 1 : 0) || a[1] - b[1]);
}
function saveWorldHidden() {
  try { localStorage.setItem(WORLD_HIDDEN_KEY, JSON.stringify(worldHidden)); } catch (error) { /* egal */ }
}

/* Kurven-Geometrie (viewBox-Einheiten) */
const WC = { x0: 24, w: 952, amp: 56, laneH: 32, labelW: 78 };
const wcX = lon => WC.x0 + (lon + 180) / 360 * WC.w;

function worldCurveLayout(visible) {
  const items = visible.map(([city, i]) => ({ city, i, x: wcX(WORLD_LON[city[0]]), lane: 0 }))
    .sort((a, b) => a.x - b.x);
  const lastRight = [];
  items.forEach(item => {
    item.lx = Math.min(Math.max(item.x, WC.x0 + WC.labelW / 2), WC.x0 + WC.w - WC.labelW / 2);
    let lane = lastRight.findIndex(right => item.lx - WC.labelW / 2 >= right + 4);
    if (lane < 0) { lane = lastRight.length; lastRight.push(0); }
    lastRight[lane] = item.lx + WC.labelW / 2;
    item.lane = lane;
  });
  const lanes = Math.max(1, lastRight.length);
  const y0 = 6 + lanes * WC.laneH + 18 + WC.amp;   // Horizont
  return { items, lanes, y0, height: y0 + WC.amp + 34 };
}

function worldCurveMarkup(visible) {
  if (!visible.length) {
    return '<div class="world-empty" style="flex:1">Alle Städte sind ausgeblendet – unten wieder einblenden.</div>';
  }
  const { items, y0, height } = worldCurveLayout(visible);
  const top = y0 - WC.amp, bottom = y0 + WC.amp;
  const grid = [-150, -120, -90, -60, -30, 0, 30, 60, 90, 120, 150].map(lon =>
    `<line x1="${wcX(lon).toFixed(1)}" y1="${top - 6}" x2="${wcX(lon).toFixed(1)}" y2="${bottom + 6}" stroke="#1d3550" stroke-width="1"/>`).join('');
  const cities = items.map(item => {
    const [name, , home] = item.city;
    const ly = 10 + item.lane * WC.laneH;
    return `<g data-wc="${item.i}" class="${home ? 'wc-home' : ''}">
      <line data-wc-line x1="${item.x.toFixed(1)}" y1="${ly + 30}" x2="${item.x.toFixed(1)}" y2="${y0}" stroke="#4a6d8c" stroke-width="1"/>
      <circle data-wc-dot cx="${item.x.toFixed(1)}" cy="${y0}" r="6.5" fill="#f2c14e" stroke="#0b1727" stroke-width="2"/>
      <text class="wc-name" x="${item.lx.toFixed(1)}" y="${ly + 10}" text-anchor="middle">${escapeLiveHtml(name.replace(' D.C.', ''))}</text>
      <text class="wc-time" data-wc-time x="${item.lx.toFixed(1)}" y="${ly + 27}" text-anchor="middle">--:--</text>
      <g data-world-hide="${escapeLiveHtml(name)}" role="button" aria-label="${escapeLiveHtml(name)} ausblenden">
        <circle cx="${(item.lx + WC.labelW / 2 + 1).toFixed(1)}" cy="${ly + 6}" r="11" fill="transparent"/>
        <text class="wc-x" x="${(item.lx + WC.labelW / 2 + 1).toFixed(1)}" y="${ly + 10}" text-anchor="middle">✕</text>
      </g></g>`;
  }).join('');
  return `<div class="wc-wrap">
    <svg class="wc-svg" viewBox="0 0 1000 ${height}" preserveAspectRatio="xMidYMid meet" role="img" aria-label="Weltzeit auf der Tageskurve der Sonne">
      <defs><linearGradient id="wcFill" gradientUnits="userSpaceOnUse" x1="0" y1="${top}" x2="0" y2="${bottom}">
        <stop offset="0" stop-color="#f2c14e" stop-opacity=".45"/><stop offset=".5" stop-color="#f2c14e" stop-opacity=".08"/>
        <stop offset=".5" stop-color="#3a5f8a" stop-opacity=".12"/><stop offset="1" stop-color="#3a5f8a" stop-opacity=".45"/></linearGradient></defs>
      <rect x="${WC.x0}" y="${top - 6}" width="${WC.w}" height="${2 * WC.amp + 12}" rx="10" fill="#0c1c2d"/>
      <rect data-wc-night="0" y="${top - 6}" height="${2 * WC.amp + 12}" fill="#02060f" opacity=".55"/>
      <rect data-wc-night="1" y="${top - 6}" height="${2 * WC.amp + 12}" fill="#02060f" opacity=".55"/>
      ${grid}
      <line x1="${WC.x0}" y1="${y0}" x2="${WC.x0 + WC.w}" y2="${y0}" stroke="#527fa3" stroke-width="1.5" stroke-dasharray="6 5"/>
      <path data-wc-area fill="url(#wcFill)" d=""/>
      <path data-wc-curve fill="none" stroke="#f2c14e" stroke-width="3" d=""/>
      <g data-wc-sun><circle r="26" fill="#f2c14e" opacity=".22"/><circle r="15" fill="#f6cf6b"/>
        <g stroke="#f6cf6b" stroke-width="2.5" stroke-linecap="round">${Array.from({ length: 8 }, (_, k) => {
          const a = k * Math.PI / 4;
          return `<line x1="${(19 * Math.cos(a)).toFixed(1)}" y1="${(19 * Math.sin(a)).toFixed(1)}" x2="${(25 * Math.cos(a)).toFixed(1)}" y2="${(25 * Math.sin(a)).toFixed(1)}"/>`;
        }).join('')}</g></g>
      <g data-wc-moon><circle r="12" fill="#dfe6f2"/><circle cx="5" cy="-3" r="10" fill="#0c1c2d"/></g>
      <text x="${WC.x0 + 8}" y="${bottom + 24}" fill="#7898b6" font-size="11">180° W</text>
      <text x="${wcX(0)}" y="${bottom + 24}" fill="#7898b6" font-size="11" text-anchor="middle">0°</text>
      <text x="${WC.x0 + WC.w - 8}" y="${bottom + 24}" fill="#7898b6" font-size="11" text-anchor="end">180° O</text>
      ${cities}
    </svg>
    <div class="wc-note">☀ Die Sonne steht gerade über <b data-wc-sunlon></b> · dunkle Fläche = Nacht · Punkte zeigen, wo die Städte zur Sonne liegen (schematisch)</div>
  </div>`;
}

function worldCardsMarkup(visible) {
  const ticks = Array.from({ length: 12 }, (_, i) => {
    const a = i * 30 * Math.PI / 180;
    return `<line class="tick" x1="${(50 + 40 * Math.sin(a)).toFixed(1)}" y1="${(50 - 40 * Math.cos(a)).toFixed(1)}" x2="${(50 + 46 * Math.sin(a)).toFixed(1)}" y2="${(50 - 46 * Math.cos(a)).toFixed(1)}"/>`;
  }).join('');
  const n = visible.length;
  const cols = n <= 1 ? 1 : n <= 3 ? n : n <= 4 ? 2 : n <= 9 ? 3 : 4;
  const scale = n <= 1 ? 1.8 : n <= 4 ? 1.4 : n <= 6 ? 1.2 : n <= 9 ? 1.1 : 1;
  const cards = worldSorted(visible).map(([[name, tz, home], i]) => `<div class="world-card${home ? ' home' : ''}" data-world="${i}">
      <div class="world-grip" data-world-grip title="Ziehen zum Verschieben" aria-label="${escapeLiveHtml(name)} verschieben">⠿</div>
      <svg class="world-clock" viewBox="0 0 100 100" aria-hidden="true"><circle class="face" cx="50" cy="50" r="47"/>${ticks}
        <line class="hand hh" x1="50" y1="50" x2="50" y2="28"/><line class="hand mm" x1="50" y1="50" x2="50" y2="16"/></svg>
      <div class="world-info"><div class="world-city">${escapeLiveHtml(name)}</div>
        <div class="world-time" data-w="time">--:--</div><div class="world-sub" data-w="sub"></div></div>
      <button type="button" class="world-x" data-world-hide="${escapeLiveHtml(name)}" aria-label="${escapeLiveHtml(name)} ausblenden">✕</button>
    </div>`).join('');
  return `<div class="world-grid" style="--cols:${cols};--ws:${scale}">${cards || '<div class="world-empty">Alle Städte sind ausgeblendet – unten wieder einblenden.</div>'}</div>`;
}

function worldMarkup() {
  const visible = WORLD_CITIES.map((city, i) => [city, i]).filter(([city]) => !worldHidden.includes(city[0]));
  const hiddenBar = worldHidden.length
    ? `<div class="world-hidden"><span>Ausgeblendet:</span>${worldHidden.map(name =>
      `<button type="button" data-world-show="${escapeLiveHtml(name)}">+ ${escapeLiveHtml(name)}</button>`).join('')}
        <button type="button" data-world-show="*">Alle einblenden</button></div>`
    : '';
  return `<section class="live-page-panel world-panel">
    <div class="live-page-head"><div><div class="live-room-kicker"></div><h2>Weltzeit<span class="world-views">
        <button type="button" data-world-view="curve" class="${worldView === 'curve' ? 'active' : ''}">Sonnenkurve</button>
        <button type="button" data-world-view="cards" class="${worldView === 'cards' ? 'active' : ''}">Karten</button>
        ${worldView === 'cards' && worldOrder ? '<button type="button" class="world-sort" data-world-sort>↺ Nach Zeit ordnen</button>' : ''}</span></h2></div>
      <span class="live-room-footer">Zeitunterschied zu Lörrach · ✕ blendet aus${worldView === 'cards' ? ' · ⠿ zum Verschieben ziehen' : ''}</span></div>
    ${worldView === 'curve' ? worldCurveMarkup(visible) : worldCardsMarkup(visible)}
    ${hiddenBar}
  </section>`;
}

function attachWorldHandlers(slide) {
  slide.addEventListener('pointerdown', event => {
    const grip = event.target.closest('[data-world-grip]');
    if (!grip) return;
    event.stopPropagation();   // kein Karussell-Wischen
    event.preventDefault();
    const card = grip.closest('[data-world]');
    const grid = card.parentElement;
    clearTimeout(liveTimer);
    card.classList.add('dragging');
    const pid = event.pointerId;
    const move = e => {
      if (e.pointerId !== pid) return;
      const target = document.elementsFromPoint(e.clientX, e.clientY)
        .map(el => el.closest && el.closest('[data-world]'))
        .find(el => el && el !== card && el.parentElement === grid);
      if (!target) return;
      const cards = [...grid.children];
      if (cards.indexOf(card) < cards.indexOf(target)) target.after(card); else target.before(card);
    };
    const end = e => {
      if (e && e.pointerId !== pid) return;
      document.removeEventListener('pointermove', move);
      document.removeEventListener('pointerup', end);
      document.removeEventListener('pointercancel', end);
      card.classList.remove('dragging');
      worldOrder = [...grid.querySelectorAll('[data-world]')].map(c => WORLD_CITIES[+c.dataset.world][0]);
      saveWorldOrder();
      slide.innerHTML = worldMarkup();
      updateWorld(slide);
      scheduleLiveAdvance();
    };
    document.addEventListener('pointermove', move);
    document.addEventListener('pointerup', end);
    document.addEventListener('pointercancel', end);
  });
  slide.addEventListener('click', event => {
    if (event.target.closest('[data-world-sort]')) {
      worldOrder = null;
      saveWorldOrder();
      slide.innerHTML = worldMarkup();
      updateWorld(slide);
      return;
    }
    const hide = event.target.closest('[data-world-hide]');
    const show = event.target.closest('[data-world-show]');
    const view = event.target.closest('[data-world-view]');
    if (!hide && !show && !view) return;
    if (view) {
      worldView = view.dataset.worldView;
      try { localStorage.setItem(WORLD_VIEW_KEY, worldView); } catch (error) { /* egal */ }
    } else if (hide) {
      if (!worldHidden.includes(hide.dataset.worldHide)) worldHidden.push(hide.dataset.worldHide);
    } else if (show.dataset.worldShow === '*') {
      worldHidden = [];
    } else {
      worldHidden = worldHidden.filter(name => name !== show.dataset.worldShow);
    }
    saveWorldHidden();
    slide.innerHTML = worldMarkup();
    updateWorld(slide);
  });
}

function updateWorld(slide) {
  const now = new Date();
  const homeOffset = tzOffsetMinutes(now, HOME_TZ);
  slide.querySelectorAll('[data-world]').forEach(card => {
    const [name, tz, home] = WORLD_CITIES[+card.dataset.world];
    const q = zonedParts(now, tz);
    card.querySelector('[data-w="time"]').textContent = `${pad2(q.hour)}:${pad2(q.minute)}`;
    const diff = (tzOffsetMinutes(now, tz) - homeOffset) / 60;
    const wd = WEEKDAYS[new Date(Date.UTC(q.year, q.month - 1, q.day)).getUTCDay()].slice(0, 2);
    const diffText = home ? 'Heimat' : diff === 0 ? 'gleiche Zeit'
      : `${diff > 0 ? '+' : '−'}${fmtNum(Math.abs(diff), Number.isInteger(diff) ? 0 : 1)} Std`;
    card.querySelector('[data-w="sub"]').textContent =
      `${wd} ${pad2(q.day)}.${pad2(q.month)}. · ${diffText}`;
    card.classList.toggle('night', q.hour < 6 || q.hour >= 20);
    const hh = card.querySelector('.hh'), mm = card.querySelector('.mm');
    hh.style.transform = `rotate(${((q.hour % 12) + q.minute / 60) * 30}deg)`;
    mm.style.transform = `rotate(${(q.minute + q.second / 60) * 6}deg)`;
  });
  const svg = slide.querySelector('.wc-svg');
  if (!svg) return;
  const utcHours = now.getUTCHours() + now.getUTCMinutes() / 60 + now.getUTCSeconds() / 3600;
  let sunLon = (12 - utcHours) * 15;
  sunLon = ((sunLon + 540) % 360) - 180;
  const first = svg.querySelector('[data-wc]');
  const lines = svg.querySelectorAll('[data-wc]');
  const y0 = +svg.querySelector('line[stroke-dasharray]').getAttribute('y1');
  const cosAt = lon => Math.cos((lon - sunLon) * Math.PI / 180);
  let d = '';
  for (let lon = -180; lon <= 180; lon += 3) {
    d += `${d ? 'L' : 'M'}${wcX(lon).toFixed(1)} ${(y0 - WC.amp * cosAt(lon)).toFixed(1)}`;
  }
  svg.querySelector('[data-wc-curve]').setAttribute('d', d);
  svg.querySelector('[data-wc-area]').setAttribute('d',
    `${d}L${wcX(180).toFixed(1)} ${y0}L${wcX(-180).toFixed(1)} ${y0}Z`);
  svg.querySelector('[data-wc-sun]').setAttribute('transform',
    `translate(${wcX(sunLon).toFixed(1)} ${y0 - WC.amp})`);
  let moonLon = sunLon + 180; if (moonLon > 180) moonLon -= 360;
  svg.querySelector('[data-wc-moon]').setAttribute('transform',
    `translate(${wcX(moonLon).toFixed(1)} ${y0 + WC.amp})`);
  // Nachtseite: Längen von sunLon+90 bis sunLon+270
  let nightStart = sunLon + 90; if (nightStart > 180) nightStart -= 360;
  const nightEnd = nightStart + 180;
  const rects = svg.querySelectorAll('[data-wc-night]');
  const setRect = (rect, from, to) => {
    rect.setAttribute('x', wcX(from).toFixed(1));
    rect.setAttribute('width', Math.max(0, wcX(to) - wcX(from)).toFixed(1));
  };
  if (nightEnd <= 180) { setRect(rects[0], nightStart, nightEnd); setRect(rects[1], 0, 0); }
  else { setRect(rects[0], nightStart, 180); setRect(rects[1], -180, nightEnd - 360); }
  const lonText = `${Math.abs(Math.round(sunLon))}° ${sunLon >= 0 ? 'O' : 'W'}`;
  const noteEl = slide.querySelector('[data-wc-sunlon]');
  if (noteEl) noteEl.textContent = lonText;
  const homeParts = zonedParts(now, HOME_TZ);
  lines.forEach(group => {
    const [name, tz] = WORLD_CITIES[+group.dataset.wc];
    const q = zonedParts(now, tz);
    const y = y0 - WC.amp * cosAt(WORLD_LON[name]);
    const day = cosAt(WORLD_LON[name]) > 0;
    group.querySelector('[data-wc-dot]').setAttribute('cy', y.toFixed(1));
    group.querySelector('[data-wc-dot]').setAttribute('fill', day ? '#f2c14e' : '#6fa3d8');
    group.querySelector('[data-wc-line]').setAttribute('y2', y.toFixed(1));
    const other = q.day !== homeParts.day
      ? ' ' + WEEKDAYS[new Date(Date.UTC(q.year, q.month - 1, q.day)).getUTCDay()].slice(0, 2) : '';
    group.querySelector('[data-wc-time]').textContent = `${pad2(q.hour)}:${pad2(q.minute)}${other}`;
  });
}

function tickLive() {
  const ov = document.querySelector('.live-slide[data-type="overview"]');
  if (ov) {
    const q = zonedParts(new Date(), HOME_TZ);
    ov.querySelector('[data-ov="hm"]').textContent = `${pad2(q.hour)}:${pad2(q.minute)}`;
    ov.querySelector('[data-ov="s"]').textContent = pad2(q.second);
    updateOverviewAstro(ov, false);
  }
  const world = document.querySelector('.live-slide[data-type="world"]');
  if (world) updateWorld(world);
}
setInterval(tickLive, 1000);


/* ── Zeitraum-Vergleich ── */
const PC_KEY = 'netatmo-period-compare-v1';
const PC_COLORS = ['#78bce4', '#e0a458', '#a393ea', '#5fc9a5', '#ef8f80', '#e8c97f', '#8fb6cf', '#c78278'];
/* Beliebig viele Reihen: nach den ersten 8 Farben werden weitere gleichmäßig verteilt erzeugt */
function pcColor(i) {
  if (i < PC_COLORS.length) return PC_COLORS[i];
  const k = i - PC_COLORS.length;
  return `hsl(${Math.round((k * 137.508 + 20) % 360)} ${62 + (k % 3) * 8}% ${58 + (k % 2) * 8}%)`;
}
let pcState = null, pcChart = null, pcBuilt = false;

function pcModules() {
  return [...new Set([...PAYLOAD.modules, ...(PAYLOAD.locked_modules || [])])];
}
function pcPoints(sensor, module) { return PAYLOAD.data[sensor]?.[module] || []; }
function pcDateStr(ts) {
  const d = new Date(ts);
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}
function pcDefaultState() {
  const sensor = PAYLOAD.sensors.find(name => /^temp/i.test(name)) || PAYLOAD.sensors[0];
  let latest = 0;
  Object.values(PAYLOAD.data[sensor] || {}).forEach(points => {
    if (points.length) latest = Math.max(latest, points[points.length - 1][0]);
  });
  if (!latest) latest = Date.now();
  const to = pcDateStr(latest), from = pcDateStr(latest - 29 * 86400000);
  const modules = pcModules();
  const withData = modules.filter(module => pcPoints(sensor, module).length);
  const pick = [...withData, ...modules.filter(module => !withData.includes(module))].slice(0, 2);
  return { sensor, agg: 'auto', overlay: true, rows: pick.map(module => ({ module, from, to })) };
}
function pcLoadState() {
  const fallback = pcDefaultState();
  try {
    const saved = JSON.parse(localStorage.getItem(PC_KEY) || 'null');
    const dateOk = value => /^\d{4}-\d{2}-\d{2}$/.test(value);
    if (!saved || !PAYLOAD.sensors.includes(saved.sensor) || !Array.isArray(saved.rows)) return fallback;
    const modules = pcModules();
    const rows = saved.rows.filter(row => modules.includes(row.module) && dateOk(row.from) && dateOk(row.to))
      ;
    if (!rows.length) return fallback;
    return {
      sensor: saved.sensor, rows,
      agg: ['auto', 'raw', 'hourly', 'daily', 'weekly'].includes(saved.agg) ? saved.agg : 'auto',
      overlay: saved.overlay !== false,
    };
  } catch (error) { return fallback; }
}
function pcSave() {
  try { localStorage.setItem(PC_KEY, JSON.stringify(pcState)); } catch (error) { /* egal */ }
}

function pcRenderRows() {
  const box = document.getElementById('pcRows');
  const modules = pcModules();
  box.replaceChildren();
  pcState.rows.forEach((row, i) => {
    const el = document.createElement('div');
    el.className = 'pc-row';
    el.style.setProperty('--c', pcColor(i));
    const options = modules.map(module => {
      const locked = PAYLOAD.locked_modules?.includes(module) && !pcPoints(pcState.sensor, module).length;
      return `<option value="${escapeLiveHtml(module)}"${module === row.module ? ' selected' : ''}>${locked ? '🔒 ' : ''}${escapeLiveHtml(module)}</option>`;
    }).join('');
    el.innerHTML = `<select data-i="${i}" data-f="module" aria-label="Station">${options}</select>
      <input type="date" data-i="${i}" data-f="from" value="${row.from}" aria-label="Von">
      <span class="pc-sep">bis</span>
      <input type="date" data-i="${i}" data-f="to" value="${row.to}" aria-label="Bis">
      <button type="button" data-act="shift" data-i="${i}" title="Zeile mit einem Jahr früher kopieren">⧉ Vorjahr</button>
      <button type="button" data-act="remove" data-i="${i}" aria-label="Reihe entfernen"${pcState.rows.length <= 1 ? ' disabled' : ''}>✕</button>`;
    box.appendChild(el);
  });
}

function pcBuildUI() {
  const sensorSelect = document.getElementById('pcSensor');
  sensorSelect.innerHTML = PAYLOAD.sensors.map(name =>
    `<option value="${escapeLiveHtml(name)}">${escapeLiveHtml(liveSensorLabel(name))}${PAYLOAD.units[name] ? ' (' + escapeLiveHtml(PAYLOAD.units[name]) + ')' : ''}</option>`).join('');
  sensorSelect.value = pcState.sensor;
  document.getElementById('pcAgg').value = pcState.agg;
  document.getElementById('pcOverlay').checked = pcState.overlay;
  sensorSelect.addEventListener('change', () => { pcState.sensor = sensorSelect.value; pcSave(); pcRenderRows(); pcRun(); });
  document.getElementById('pcAgg').addEventListener('change', event => { pcState.agg = event.target.value; pcSave(); pcRun(); });
  document.getElementById('pcOverlay').addEventListener('change', event => { pcState.overlay = event.target.checked; pcSave(); pcRun(); });
  document.getElementById('pcAdd').addEventListener('click', () => {
    const last = pcState.rows[pcState.rows.length - 1];
    pcState.rows.push({ ...last });
    pcSave(); pcRenderRows(); pcRun();
  });
  const rows = document.getElementById('pcRows');
  rows.addEventListener('change', event => {
    const input = event.target.closest('[data-f]');
    if (!input) return;
    const row = pcState.rows[+input.dataset.i];
    if (input.value) row[input.dataset.f] = input.value;
    if (row.from > row.to) { const t = row.from; row.from = row.to; row.to = t; pcRenderRows(); }
    pcSave(); pcRun();
  });
  rows.addEventListener('click', event => {
    const button = event.target.closest('[data-act]');
    if (!button) return;
    const i = +button.dataset.i;
    if (button.dataset.act === 'remove' && pcState.rows.length > 1) {
      pcState.rows.splice(i, 1);
    } else if (button.dataset.act === 'shift') {
      const row = pcState.rows[i];
      const back = value => { const d = new Date(value + 'T00:00:00'); d.setFullYear(d.getFullYear() - 1); return pcDateStr(d.getTime()); };
      pcState.rows.splice(i + 1, 0, { module: row.module, from: back(row.from), to: back(row.to) });
    }
    pcSave(); pcRenderRows(); pcRun();
  });
  pcRenderRows();
}

function pcAggMode(spanMs) {
  if (pcState.agg !== 'auto') return pcState.agg;
  const days = spanMs / 86400000;
  return days <= 3 ? 'raw' : days <= 21 ? 'hourly' : days <= 250 ? 'daily' : 'weekly';
}
function pcBucket(ts, mode) {
  if (mode === 'hourly') return Math.floor(ts / 3600000) * 3600000;
  const d = new Date(ts);
  d.setHours(0, 0, 0, 0);
  if (mode === 'weekly') d.setDate(d.getDate() - ((d.getDay() + 6) % 7));
  return d.getTime();
}
function pcSeries(row, mode, sum) {
  const t0 = new Date(row.from + 'T00:00:00').getTime();
  const t1 = new Date(row.to + 'T00:00:00').getTime() + 86400000;
  const pts = pcPoints(pcState.sensor, row.module).filter(([ts, v]) => ts >= t0 && ts < t1 && v != null);
  let out;
  if (mode === 'raw') {
    out = pts.map(([ts, v]) => ({ ts, v }));
  } else {
    const buckets = new Map();
    pts.forEach(([ts, v]) => {
      const key = pcBucket(ts, mode), e = buckets.get(key);
      if (e) { e.s += v; e.n += 1; } else buckets.set(key, { s: v, n: 1 });
    });
    out = [...buckets.entries()].sort((a, b) => a[0] - b[0])
      .map(([ts, e]) => ({ ts, v: sum ? e.s : e.s / e.n }));
  }
  let min = Infinity, max = -Infinity, total = 0;
  pts.forEach(([, v]) => { if (v < min) min = v; if (v > max) max = v; total += v; });
  return { t0, t1, out, n: pts.length, min, max, mean: pts.length ? total / pts.length : null };
}

function pcRun() {
  if (!pcState) return;
  const msg = document.getElementById('pcMsg');
  const unit = PAYLOAD.units[pcState.sensor] || '';
  const sum = /rain|regen/i.test(pcState.sensor);
  const spans = pcState.rows.map(row => new Date(row.to + 'T00:00:00') - new Date(row.from + 'T00:00:00') + 86400000);
  const mode = pcAggMode(Math.max(...spans));
  const fmtDay = value => new Date(value + 'T00:00:00').toLocaleDateString('de-DE');
  const series = pcState.rows.map((row, i) => ({ row, i, ...pcSeries(row, mode, sum) }));
  const anyData = series.some(item => item.out.length);
  const lockedMissing = pcState.rows.some(row =>
    PAYLOAD.locked_modules?.includes(row.module) && !pcPoints(pcState.sensor, row.module).length);
  msg.textContent = !anyData
    ? 'Für die gewählten Stationen und Zeiträume gibt es keine Daten.' +
      (lockedMissing ? ' Innenraum-Stationen sind gesperrt – bitte im Live-Tab entsperren.' : '')
    : (lockedMissing ? 'Hinweis: Mindestens eine Innenraum-Station ist noch gesperrt (Live-Tab entsperren).' : '') +
      ` Auflösung: ${{ raw: 'Rohwerte', hourly: 'Stundenmittel', daily: 'Tagesmittel', weekly: 'Wochenmittel' }[mode]
      .replace('mittel', sum ? 'summe' : 'mittel')}`;
  const overlay = pcState.overlay;
  const DAY = 86400000;
  const spanDays = Math.max(...spans) / DAY;
  const stepsDays = [1, 2, 5, 7, 14, 30, 61, 91, 183];
  const stepMs = spanDays <= 3 ? 6 * 3600000 : (stepsDays.find(d => spanDays / d <= 14) || 365) * DAY;
  const datasets = series.map(item => ({
    label: `${item.row.module} · ${fmtDay(item.row.from)}–${fmtDay(item.row.to)}`,
    data: item.out.map(p => ({ x: overlay ? p.ts - item.t0 : p.ts, y: p.v, ts: p.ts })),
    borderColor: pcColor(item.i),
    backgroundColor: pcColor(item.i),
    borderWidth: 2, tension: .15,
    pointRadius: item.out.length <= 60 ? 3 : 0, pointHitRadius: 10,
  }));
  const xScale = overlay
    ? {
      type: 'linear', ticks: {
        stepSize: stepMs, color: '#8b949e', maxRotation: 0,
        callback: value => {
          const day = Math.floor((value + 5400000) / DAY) + 1;
          if (stepMs >= DAY) return `Tag ${day}`;
          return `Tag ${day}, ${pad2(Math.round(((value % DAY) + DAY) % DAY / 3600000) % 24)}:00`;
        },
      },
      grid: { color: '#21262d' },
    }
    : { type: 'time', ticks: { color: '#8b949e' }, grid: { color: '#21262d' } };
  const config = {
    type: 'line', data: { datasets },
    options: {
      responsive: true, maintainAspectRatio: false, animation: false, parsing: false,
      interaction: { mode: 'nearest', axis: 'x', intersect: false },
      scales: {
        x: xScale,
        y: { title: { display: Boolean(unit), text: unit, color: '#8b949e' }, ticks: { color: '#8b949e' }, grid: { color: '#21262d' } },
      },
      plugins: {
        datalabels: { display: false },
        legend: { labels: { color: '#c9d1d9', usePointStyle: true } },
        tooltip: {
          callbacks: {
            title: items => items.length
              ? new Date(items[0].raw.ts).toLocaleString('de-DE', mode === 'raw' || mode === 'hourly'
                ? { dateStyle: 'medium', timeStyle: 'short' } : { dateStyle: 'medium' }) : '',
            label: item => `${item.dataset.label.split(' · ')[0]}: ${Number(item.raw.y).toLocaleString('de-DE', { maximumFractionDigits: 2 })} ${unit}`,
          },
        },
      },
    },
  };
  if (pcChart) pcChart.destroy();
  pcChart = new Chart(document.getElementById('pcChart').getContext('2d'), config);

  const f = value => value == null || !isFinite(value) ? '—'
    : Number(value).toLocaleString('de-DE', { maximumFractionDigits: 2 });
  document.getElementById('pcTable').innerHTML = `<table><thead><tr>
      <th>Reihe</th><th>Zeitraum</th><th>Messwerte</th><th>Min</th><th>Ø</th><th>Max</th></tr></thead><tbody>${
    series.map(item => `<tr style="--c:${pcColor(item.i)}">
      <td><span class="pc-dot"></span>${escapeLiveHtml(item.row.module)}</td>
      <td>${fmtDay(item.row.from)} – ${fmtDay(item.row.to)}</td><td>${item.n.toLocaleString('de-DE')}</td>
      <td>${f(item.min)} ${escapeLiveHtml(unit)}</td><td>${f(item.mean)} ${escapeLiveHtml(unit)}</td><td>${f(item.max)} ${escapeLiveHtml(unit)}</td></tr>`).join('')}
    </tbody></table>`;
}

function pcShow() {
  if (!pcBuilt) { pcState = pcLoadState(); pcBuildUI(); pcBuilt = true; }
  pcRun();
}
function pcRefresh() {
  if (!pcBuilt) return;
  pcRenderRows();
  if (!document.getElementById('app-pc').hidden) pcRun();
}

function applyLiveInterval() {
  const input = document.getElementById('liveInterval');
  const seconds = Number(input.value);
  const status = document.getElementById('liveStatus');
  if (!Number.isInteger(seconds) || seconds < 1 || seconds > 3600) {
    status.textContent = 'Bitte 1 bis 3600 Sekunden eingeben.';
    input.focus();
    return;
  }
  liveIntervalMs = seconds * 1000;
  updateLivePauseUi();
  scheduleLiveAdvance();
}

function switchAppView(view) {
  ['live', 'data', 'pc'].forEach(name => {
    document.getElementById(`app-${name}`).hidden = name !== view;
    const tab = document.getElementById(`app-tab-${name}`);
    tab.classList.toggle('active', name === view);
    tab.setAttribute('aria-selected', String(name === view));
  });
  if (view === 'data') {
    if (flatStale) { FLAT = buildFlat(); flatStale = false; }
    requestAnimationFrame(() => requestAnimationFrame(() => renderCurrentView()));
  } else if (view === 'pc') {
    requestAnimationFrame(() => pcShow());
  }
}

function setLiveFullscreenState(on) {
  document.body.classList.toggle('live-fullscreen', on);
  document.getElementById('fullscreenButton').textContent = on ? 'Vollbild beenden' : 'Vollbild';
  window.dispatchEvent(new Event('resize'));
}

function toggleLiveFullscreen() {
  if (document.fullscreenElement) {
    document.exitFullscreen().catch(() => setLiveFullscreenState(false));
    return;
  }
  if (document.body.classList.contains('live-fullscreen')) {
    setLiveFullscreenState(false);
    return;
  }
  const root = document.documentElement;
  if (!root.requestFullscreen) {
    setLiveFullscreenState(true);   // Notlösung: nur die Seite füllt den Bildschirm
    return;
  }
  root.requestFullscreen().catch(error => {
    console.warn('Vollbild nicht verfügbar:', error);
    setLiveFullscreenState(true);
  });
}

document.addEventListener('fullscreenchange', () => {
  setLiveFullscreenState(Boolean(document.fullscreenElement));
});

/* ── Wischen (links/rechts) auch während die Animation läuft ── */
(function setupLiveSwipe() {
  const stage = document.getElementById('liveStage');
  const track = document.getElementById('liveTrack');
  let active = false, dragging = false, sx = 0, sy = 0, dx = 0, t0 = 0, pid = null;
  stage.addEventListener('pointerdown', event => {
    if (event.pointerType === 'mouse' && event.button !== 0) return;
    if (event.target.closest('input, button, textarea, select')) return;
    track.classList.remove('dragging');
    active = true; dragging = false;
    sx = event.clientX; sy = event.clientY; dx = 0; t0 = Date.now(); pid = event.pointerId;
  });
  stage.addEventListener('pointermove', event => {
    if (!active) return;
    dx = event.clientX - sx;
    const dy = event.clientY - sy;
    if (!dragging) {
      if (Math.abs(dx) > 12 && Math.abs(dx) > Math.abs(dy) * 1.2) {
        dragging = true;
        clearTimeout(liveTimer);
        track.classList.add('dragging');
        try { stage.setPointerCapture(pid); } catch (error) { /* egal */ }
      } else if (Math.abs(dy) > 12) {
        active = false;
        return;
      }
    }
    if (dragging) {
      const atEdge = (livePage === 0 && dx > 0) || (livePage === livePages.length - 1 && dx < 0);
      track.style.transform = `translateX(calc(-${livePage * 100}% + ${atEdge ? dx * 0.35 : dx}px))`;
    }
  });
  const finish = () => {
    if (!active) return;
    active = false;
    if (!dragging) return;
    dragging = false;
    track.classList.remove('dragging');
    const width = stage.clientWidth || 1;
    const fast = Math.abs(dx) / Math.max(1, Date.now() - t0) > 0.4;
    if (Math.abs(dx) > width * 0.2 || (fast && Math.abs(dx) > 30)) {
      showLivePage(livePage + (dx < 0 ? 1 : -1));
    } else {
      updateLivePage();
      scheduleLiveAdvance();
    }
  };
  stage.addEventListener('pointerup', finish);
  stage.addEventListener('pointercancel', finish);
  stage.addEventListener('lostpointercapture', finish);
  document.addEventListener('keydown', event => {
    if (document.getElementById('app-live').hidden) return;
    if (event.target.closest && event.target.closest('input, textarea, select')) return;
    if (event.key === 'ArrowRight') showLivePage(livePage + 1);
    else if (event.key === 'ArrowLeft') showLivePage(livePage - 1);
    else if (event.key === ' ' && !(event.target.closest && event.target.closest('button'))) { event.preventDefault(); toggleLivePause(); }
    else if (event.key === 'Escape' && document.body.classList.contains('live-fullscreen') &&
             !document.fullscreenElement) setLiveFullscreenState(false);
  });
})();

let aggMode    = 'raw';
let selModules = new Set();
let selSensors = new Set();
let chartInstances = {};
let favTropThreshold = 20;
let favTropCompareThreshold = 18;
let favTropCompareEnabled = true;
let favHotThreshold = 30;
let favHotCompareThreshold = 25;
let favHotCompareEnabled = true;

/* ── Helpers ── */
// Math.max/min(...array) blows the call-stack for very large arrays (raw multi-year data).
function arrMax(arr) { let m = -Infinity; for (let i = 0; i < arr.length; i++) if (arr[i] > m) m = arr[i]; return m; }
function arrMin(arr) { let m = Infinity; for (let i = 0; i < arr.length; i++) if (arr[i] < m) m = arr[i]; return m; }
function fmt(n, unit) {
  if (n === undefined || n === null) return '–';
  return n.toLocaleString('de-DE', {maximumFractionDigits:1}) + (unit ? ' ' + unit : '');
}
function fmtDate(ts) {
  return new Date(ts).toLocaleDateString('de-DE', {day:'2-digit',month:'2-digit',year:'numeric'});
}

/* ── Bucket helpers ── */
function bucketDate(dt, mode) {
  const b = new Date(dt);
  if (mode === 'hourly')  { b.setMinutes(0,0,0); }
  else if (mode === 'daily')   { b.setHours(0,0,0,0); }
  else if (mode === 'weekly')  {
    b.setHours(0,0,0,0);
    // Monday-based week start
    const dow = (b.getDay() + 6) % 7;
    b.setDate(b.getDate() - dow);
  }
  else if (mode === 'monthly') { b.setHours(0,0,0,0); b.setDate(1); }
  else if (mode === 'yearly')  { b.setHours(0,0,0,0); b.setMonth(0,1); }
  return b;
}
function bucketKey(d, mode) {
  const dt = new Date(d.ts);
  switch (mode) {
    case 'hourly':  return `${dt.getFullYear()}-${dt.getMonth()}-${dt.getDate()}-${dt.getHours()}`;
    case 'daily':   return `${dt.getFullYear()}-${dt.getMonth()}-${dt.getDate()}`;
    case 'weekly':  { const b=bucketDate(dt,'weekly'); return `${b.getFullYear()}-${b.getMonth()}-${b.getDate()}`; }
    case 'monthly': return `${dt.getFullYear()}-${dt.getMonth()}`;
    case 'yearly':  return `${dt.getFullYear()}`;
    default: return '';
  }
}

/* ── Aggregate (mean) ── */
function aggregateData(data, mode) {
  if (mode === 'raw') return data;
  const groups = {};
  data.forEach(d => {
    const key = `${d.module}|${d.sensor}|` + bucketKey(d, mode);
    if (!groups[key]) {
      const bucket = bucketDate(new Date(d.ts), mode);
      groups[key] = { ts: bucket.getTime(), module: d.module, sensor: d.sensor, unit: d.unit, vals: [] };
    }
    groups[key].vals.push(d.value);
  });
  return Object.values(groups).map(g => ({
    ts:     g.ts,
    module: g.module,
    sensor: g.sensor,
    unit:   g.unit,
    value:  Math.round(g.vals.reduce((a,b)=>a+b,0)/g.vals.length * 100) / 100,
  })).sort((a,b)=>a.ts-b.ts);
}

/* Aggregate to min/avg/max per bucket */
function aggregateMinAvgMax(data, mode) {
  const groups = {};
  data.forEach(d => {
    const key = `${d.module}|${d.sensor}|` + bucketKey(d, mode);
    if (!groups[key]) {
      const bucket = bucketDate(new Date(d.ts), mode);
      groups[key] = { ts: bucket.getTime(), module: d.module, sensor: d.sensor, unit: d.unit, vals: [] };
    }
    groups[key].vals.push(d.value);
  });
  return Object.values(groups).map(g => {
    const vs = g.vals;
    const sum = vs.reduce((a,b)=>a+b,0);
    return {
      ts: g.ts, module: g.module, sensor: g.sensor, unit: g.unit,
      min: arrMin(vs), max: arrMax(vs),
      avg: Math.round(sum/vs.length*100)/100, n: vs.length
    };
  }).sort((a,b)=>a.ts-b.ts);
}

/* ── Build flat list from compact payload ── */
function buildFlat() {
  const flat = [];
  for (const sensor of PAYLOAD.sensors) {
    const unit = PAYLOAD.units[sensor] || '';
    if (!PAYLOAD.data[sensor]) continue;
    for (const module of PAYLOAD.modules) {
      const pts = PAYLOAD.data[sensor][module];
      if (!pts) continue;
      pts.forEach(([ts, value]) => flat.push({ ts, sensor, module, unit, value }));
    }
  }
  return flat;
}
let FLAT = buildFlat();

/* ── Innenraum-Entschlüsselung (Passwort → PBKDF2 → HMAC-Keystream) ── */
function b64ToBytes(b64) {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < out.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function bytesEqual(a, b) {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a[i] ^ b[i];
  return diff === 0;
}

async function deriveLockKey(password, saltB64, iterations) {
  const enc = new TextEncoder();
  const salt = b64ToBytes(saltB64);
  const baseKey = await crypto.subtle.importKey('raw', enc.encode(password), 'PBKDF2', false, ['deriveBits']);
  const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', salt, iterations, hash: 'SHA-256' }, baseKey, 256);
  return new Uint8Array(bits);
}

async function hmacRaw(keyBytes, msgBytes) {
  const key = await crypto.subtle.importKey('raw', keyBytes, { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
  return new Uint8Array(await crypto.subtle.sign('HMAC', key, msgBytes));
}

/* Schneller HMAC-SHA256-Keystream in reinem JS: Ein WebCrypto-Aufruf pro
   32-Byte-Block waere bei ~13 MB (>400.000 Aufrufe) auf Tablets viel zu langsam.
   Innen-/Aussen-Zustand des HMAC werden einmal vorberechnet. */
const SHA256_K = new Int32Array([
  0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,
  0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,
  0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,
  0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,
  0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,
  0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,
  0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,
  0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2]);
const SHA256_IV = new Int32Array([
  0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19]);
const SHA_W = new Int32Array(64);

/* Verarbeitet einen 64-Byte-Block (als 16 Big-Endian-Woerter ab Offset) und aktualisiert h. */
function sha256Block(h, words, off) {
  const W = SHA_W;
  for (let i = 0; i < 16; i++) W[i] = words[off + i];
  for (let i = 16; i < 64; i++) {
    const x = W[i - 15], y = W[i - 2];
    const s0 = ((x >>> 7) | (x << 25)) ^ ((x >>> 18) | (x << 14)) ^ (x >>> 3);
    const s1 = ((y >>> 17) | (y << 15)) ^ ((y >>> 19) | (y << 13)) ^ (y >>> 10);
    W[i] = (W[i - 16] + s0 + W[i - 7] + s1) | 0;
  }
  let a = h[0], b = h[1], c = h[2], d = h[3], e = h[4], f = h[5], g = h[6], hh = h[7];
  for (let i = 0; i < 64; i++) {
    const S1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
    const ch = (e & f) ^ (~e & g);
    const t1 = (hh + S1 + ch + SHA256_K[i] + W[i]) | 0;
    const S0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
    const maj = (a & b) ^ (a & c) ^ (b & c);
    const t2 = (S0 + maj) | 0;
    hh = g; g = f; f = e; e = (d + t1) | 0;
    d = c; c = b; b = a; a = (t1 + t2) | 0;
  }
  h[0] = (h[0] + a) | 0; h[1] = (h[1] + b) | 0; h[2] = (h[2] + c) | 0; h[3] = (h[3] + d) | 0;
  h[4] = (h[4] + e) | 0; h[5] = (h[5] + f) | 0; h[6] = (h[6] + g) | 0; h[7] = (h[7] + hh) | 0;
}

/* Zustand nach Verarbeitung von (key XOR padByte) als erstem HMAC-Block. */
function hmacPadState(keyBytes, padByte) {
  const blk = new Uint8Array(64);
  blk.set(keyBytes);                       // Schluessel ist 32 Byte (< 64)
  for (let i = 0; i < 64; i++) blk[i] ^= padByte;
  const words = new Int32Array(16), dv = new DataView(blk.buffer);
  for (let i = 0; i < 16; i++) words[i] = dv.getInt32(i * 4, false);
  const h = new Int32Array(SHA256_IV);
  sha256Block(h, words, 0);
  return h;
}

/* XOR des Chiffrats mit dem HMAC-Keystream, in Stuecken (UI bleibt bedienbar).
   Ueberschreibt `data` an Ort und Stelle und gibt es zurueck. */
async function hmacXorKeystream(keyBytes, nonceBytes, data, onProgress) {
  const innerState = hmacPadState(keyBytes, 0x36);
  const outerState = hmacPadState(keyBytes, 0x5c);
  const msgLen = nonceBytes.length + 4;
  const padLen = Math.ceil((msgLen + 9) / 64) * 64;
  const msgBuf = new Uint8Array(padLen);
  msgBuf.set(nonceBytes, 0);
  msgBuf[msgLen] = 0x80;
  const mdv = new DataView(msgBuf.buffer);
  mdv.setUint32(padLen - 4, (64 + msgLen) * 8, false);
  const msgWords = new Int32Array(padLen / 4);
  const nBlocks = padLen / 64;
  const h = new Int32Array(8);
  const outWords = new Int32Array(16);
  outWords[8] = 0x80000000 | 0;
  outWords[15] = (64 + 32) * 8;

  const length = data.length;
  let offset = 0, counter = 0, lastYield = Date.now();
  while (offset < length) {
    mdv.setUint32(nonceBytes.length, counter, false);
    for (let i = 0; i < msgWords.length; i++) msgWords[i] = mdv.getInt32(i * 4, false);
    h.set(innerState);
    for (let k = 0; k < nBlocks; k++) sha256Block(h, msgWords, k * 16);
    for (let i = 0; i < 8; i++) outWords[i] = h[i];
    h.set(outerState);
    sha256Block(h, outWords, 0);
    const n = Math.min(32, length - offset);
    for (let i = 0; i < n; i++) {
      data[offset + i] ^= (h[i >> 2] >>> (24 - 8 * (i & 3))) & 0xff;
    }
    offset += 32;
    counter += 1;
    if ((counter & 0x3fff) === 0 && Date.now() - lastYield > 100) {
      if (onProgress) onProgress(Math.min(1, offset / length));
      await new Promise(r => setTimeout(r, 0));
      lastYield = Date.now();
    }
  }
  return data;
}

async function unlockIndoor(inputId = 'indoorPwInput', messageId = 'indoorLockMsg') {
  const enc = PAYLOAD.locked_enc;
  const msgEl = document.getElementById(messageId);
  const pwInput = document.getElementById(inputId);
  const pw = pwInput?.value || '';
  if (!enc) {
    if (msgEl) msgEl.textContent =
      'Innenraumdaten sind in diesem Export nicht enthalten. Bitte mit eingerichtetem Innenraum-Passwort neu exportieren.';
    return;
  }
  if (!pw) {
    if (msgEl) {
      msgEl.classList.add('err');
      msgEl.textContent = 'Bitte das Innenraum-Passwort eingeben.';
    }
    pwInput?.focus();
    return;
  }
  if (!msgEl || !pwInput) return;
  msgEl.classList.remove('err', 'ok');
  msgEl.textContent = 'Prüfe Passwort…';
  try {
    const key = await deriveLockKey(pw, enc.salt, enc.iterations);
    const nonce = b64ToBytes(enc.nonce);
    const ciphertext = b64ToBytes(enc.ciphertext);
    const macMsg = new Uint8Array(nonce.length + ciphertext.length);
    macMsg.set(nonce, 0);
    macMsg.set(ciphertext, nonce.length);
    const computedMac = await hmacRaw(key, macMsg);
    if (!bytesEqual(computedMac, b64ToBytes(enc.mac))) {
      msgEl.classList.add('err');
      msgEl.textContent = '❌ Falsches Passwort.';
      return;
    }
    msgEl.textContent = 'Passwort OK – entschlüssele… 0 %';
    await new Promise(r => setTimeout(r, 0));
    const plain = await hmacXorKeystream(key, nonce, ciphertext, p => {
      msgEl.textContent = 'Passwort OK – entschlüssele… ' + Math.round(p * 100) + ' %';
    });
    msgEl.textContent = 'Passwort OK – verarbeite Daten…';
    await new Promise(r => setTimeout(r, 0));
    const obj = JSON.parse(new TextDecoder().decode(plain));
    Object.keys(obj).forEach(sensor => {
      PAYLOAD.data[sensor] = PAYLOAD.data[sensor] || {};
      Object.assign(PAYLOAD.data[sensor], obj[sensor]);
      selSensors.add(sensor);
    });
    Object.values(obj).forEach(modules => {
      Object.keys(modules).forEach(module => {
        if (!PAYLOAD.modules.includes(module)) PAYLOAD.modules.push(module);
        selModules.add(module);
      });
    });
    liveLockPassword = pw;
    if (PAYLOAD.heating_enc) {
      try { mergeHeat(await decryptLiveEnc(PAYLOAD.heating_enc)); }
      catch (error) { console.warn('Heizungsdaten nicht entschlüsselbar:', error); }
    }
    if (lastLiveJson) await applyLive(lastLiveJson);
    FLAT = buildFlat();
    pwInput.value = '';
    msgEl.classList.add('ok');
    msgEl.textContent = '✅ Innenraum-Daten entsperrt.';
    buildLiveSelectors();
    renderLiveCarousel();
    buildChips('moduleChips', PAYLOAD.modules, selModules);
    buildChips('sensorChips', PAYLOAD.sensors, selSensors);
    applyFilters();
    if (typeof pcRefresh === 'function') pcRefresh();
  } catch (e) {
    msgEl.classList.add('err');
    msgEl.textContent = '❌ Fehler beim Entschlüsseln: ' + e.message;
  }
}

function refreshLiveRoomTemperature() {
  const lock = document.getElementById('liveRoomLock');
  const title = document.getElementById('liveRoomLockTitle');
  const description = document.getElementById('liveRoomLockDescription');
  const form = document.getElementById('liveRoomLockForm');
  const current = document.getElementById('liveRoomCurrent');
  const module = PAYLOAD.modules.find(
    name => name.toLocaleLowerCase('de-DE') === LIVE_ROOM_MODULE.toLocaleLowerCase('de-DE'));
  const sensor = PAYLOAD.sensors.find(name =>
    /^(temperature|temperatur)$/i.test(name) ||
    /°\s*C/i.test(PAYLOAD.units[name] || ''));
  const points = sensor && module && PAYLOAD.data[sensor]?.[module];

  if (!points?.length) {
    if (PAYLOAD.locked_modules?.includes(LIVE_ROOM_MODULE) && !PAYLOAD.locked_enc) {
      title.textContent = 'Wohnzimmerdaten nicht im Export';
      description.textContent = 'Bitte die GitHub-Pages-Datei mit eingerichtetem Innenraum-Passwort erneut exportieren.';
      form.hidden = true;
    } else {
      title.textContent = 'Wohnzimmerdaten gesperrt';
      description.textContent = 'Zum Anzeigen der privaten Innenraum-Temperatur bitte das Innenraum-Passwort eingeben.';
      form.hidden = !PAYLOAD.locked_enc;
    }
    lock.hidden = false;
    refreshLiveRoomMetrics();
    return;
  }

  lock.hidden = true;
  const now = points[points.length - 1][0];
  const visiblePoints = points.filter(([ts]) => ts >= now - LIVE_ROOM_WINDOW_MS);
  const chartPoints = visiblePoints.map(([x, y]) => ({ x, y }));
  current.textContent = Number(points[points.length - 1][1]).toLocaleString(
    'de-DE', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  document.getElementById('liveRoomUpdated').textContent =
    `Letzte Messung · ${new Date(now).toLocaleString('de-DE', {
      day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit',
    })}`;
  const targetPoints = chartPoints.length > 1
    ? [{ x: chartPoints[0].x, y: 20 }, { x: chartPoints[chartPoints.length - 1].x, y: 20 }]
    : [];
  const values = visiblePoints.map(([, value]) => value);
  const dataMin = values.reduce((min, value) => Math.min(min, value), Infinity);
  const dataMax = values.reduce((max, value) => Math.max(max, value), -Infinity);
  const config = {
    type: 'line',
    data: {
      datasets: [
        {
          label: 'Wohnzimmer',
          data: chartPoints,
          borderColor: '#78bce4',
          backgroundColor: 'rgba(77, 145, 190, .16)',
          borderWidth: 3,
          pointRadius: 0,
          pointHitRadius: 12,
          tension: .24,
          fill: true,
        },
        {
          label: '20 °C',
          data: targetPoints,
          borderColor: '#d8bd83',
          borderWidth: 2,
          borderDash: [9, 7],
          pointRadius: 0,
          fill: false,
        },
      ],
    },
    options: {
      animation: { duration: 650 },
      maintainAspectRatio: false,
      normalized: true,
      parsing: false,
      interaction: { intersect: false, mode: 'index' },
      plugins: {
        legend: {
          display: true,
          labels: { color: '#91abc4', usePointStyle: true, boxWidth: 10, padding: 18 },
        },
        tooltip: {
          backgroundColor: '#10253b',
          borderColor: '#294763',
          borderWidth: 1,
          titleColor: '#b7d8ee',
          bodyColor: '#a9c9e8',
          callbacks: {
            label: context => ` ${context.dataset.label}: ${context.parsed.y.toLocaleString('de-DE', { maximumFractionDigits: 1 })} °C`,
          },
        },
      },
      scales: {
        x: {
          type: 'time',
          min: now - LIVE_ROOM_WINDOW_MS,
          max: now,
          grid: { color: 'rgba(101, 139, 173, .12)' },
          border: { color: '#294763' },
          ticks: { color: '#7898b6', maxTicksLimit: 8, maxRotation: 0 },
        },
        y: {
          suggestedMin: Math.min(16, dataMin - 1),
          suggestedMax: Math.max(24, dataMax + 1),
          grid: {
            color: context => Math.abs(context.tick.value - 20) < .001
              ? 'rgba(216, 189, 131, .32)'
              : 'rgba(101, 139, 173, .12)',
          },
          border: { color: '#294763' },
          ticks: {
            color: '#7898b6',
            callback: value => `${Number(value).toLocaleString('de-DE', { maximumFractionDigits: 0 })}°`,
          },
        },
      },
    },
  };

  if (liveRoomChart) {
    liveRoomChart.data = config.data;
    liveRoomChart.options = config.options;
    liveRoomChart.update();
  } else {
    liveRoomChart = new Chart(
      document.getElementById('liveRoomChart').getContext('2d'), config);
  }
  refreshLiveRoomMetrics();
}

function getLiveRoomSeries(kind) {
  const module = PAYLOAD.modules.find(
    name => name.toLocaleLowerCase('de-DE') === LIVE_ROOM_MODULE.toLocaleLowerCase('de-DE'));
  if (!module) return [];
  const patterns = {
    temperature: /temp|temperatur/i,
    co2: /co.?2/i,
    humidity: /humidity|hum|feucht/i,
  };
  const sensor = PAYLOAD.sensors.find(name => {
    const unit = PAYLOAD.units[name] || '';
    if (patterns[kind].test(name)) return true;
    if (kind === 'temperature') return /°\s*C/i.test(unit);
    if (kind === 'co2') return /ppm/i.test(unit);
    return unit === '%';
  });
  return sensor ? PAYLOAD.data[sensor]?.[module] || [] : [];
}

function liveRoomChartConfig(points, label, color, unit, options = {}) {
  const latestTs = points[points.length - 1][0];
  const minTs = latestTs - LIVE_ROOM_WINDOW_MS;
  const visible = points.filter(([ts]) => ts >= minTs).map(([x, y]) => ({ x, y }));
  const thresholds = options.thresholds || [];
  const datasets = [{
    label,
    data: visible,
    borderColor: color,
    backgroundColor: options.fillColor || 'rgba(77, 145, 190, .12)',
    borderWidth: 3,
    pointRadius: 0,
    pointHitRadius: 12,
    tension: .2,
    fill: Boolean(options.fillColor),
    ...(options.segment ? { segment: options.segment } : {}),
  }];
  thresholds.forEach(threshold => datasets.push({
    label: threshold.label,
    data: [{ x: minTs, y: threshold.value }, { x: latestTs, y: threshold.value }],
    borderColor: threshold.color,
    borderWidth: threshold.width || 2,
    borderDash: threshold.dash || [8, 7],
    pointRadius: 0,
    fill: false,
  }));
  return {
    type: 'line',
    data: { datasets },
    options: {
      animation: { duration: 450 },
      maintainAspectRatio: false,
      normalized: true,
      parsing: false,
      interaction: { intersect: false, mode: 'index' },
      plugins: {
        legend: {
          labels: { color: '#91abc4', usePointStyle: true, boxWidth: 10, padding: 18 },
        },
        tooltip: {
          backgroundColor: '#10253b',
          borderColor: '#294763',
          borderWidth: 1,
          titleColor: '#b7d8ee',
          bodyColor: '#a9c9e8',
          callbacks: {
            label: context => ` ${context.dataset.label}: ${context.parsed.y.toLocaleString('de-DE', { maximumFractionDigits: 1 })} ${unit}`,
          },
        },
      },
      scales: {
        x: {
          type: 'time',
          min: minTs,
          max: latestTs,
          grid: { color: 'rgba(101, 139, 173, .12)' },
          border: { color: '#294763' },
          ticks: { color: '#7898b6', maxTicksLimit: 8, maxRotation: 0 },
        },
        y: {
          ...(options.min !== undefined ? { min: options.min } : {}),
          ...(options.max !== undefined ? { max: options.max } : {}),
          ...(options.suggestedMin !== undefined ? { suggestedMin: options.suggestedMin } : {}),
          ...(options.suggestedMax !== undefined ? { suggestedMax: options.suggestedMax } : {}),
          grid: {
            color: context => thresholds.some(threshold =>
              Math.abs(context.tick.value - threshold.value) < .001)
              ? 'rgba(216, 189, 131, .24)'
              : 'rgba(101, 139, 173, .12)',
          },
          border: { color: '#294763' },
          ticks: {
            color: '#7898b6',
            callback: value => `${Number(value).toLocaleString('de-DE', { maximumFractionDigits: 0 })}${unit}`,
          },
        },
      },
    },
  };
}

function updateLiveRoomChart(chartRef, canvasId, points, label, color, unit, options) {
  if (!points.length) return null;
  const config = liveRoomChartConfig(points, label, color, unit, options);
  if (chartRef) {
    chartRef.data = config.data;
    chartRef.options = config.options;
    chartRef.update();
    return chartRef;
  }
  return new Chart(document.getElementById(canvasId).getContext('2d'), config);
}

let liveRoomCO2Chart = null;
let liveRoomHumidityChart = null;

function refreshLiveRoomMetrics() {
  const co2 = getLiveRoomSeries('co2');
  const humidity = getLiveRoomSeries('humidity');
  const temperature = getLiveRoomSeries('temperature');
  const co2Lock = document.getElementById('liveRoomCO2Lock');
  const humidityLock = document.getElementById('liveRoomHumidityLock');
  const analysisLock = document.getElementById('liveAnalysisLock');
  co2Lock.hidden = co2.length > 0;
  humidityLock.hidden = humidity.length > 0;
  analysisLock.hidden = Boolean(co2.length || humidity.length || temperature.length);

  if (co2.length) {
    const value = co2[co2.length - 1][1];
    const status = value < 800 ? 'Gute, frische Luft'
      : value < 1000 ? 'Gut · Lüften bei Bedarf'
        : value < 1400 ? 'Lüften empfohlen'
          : value < 2000 ? 'Hohe CO₂-Konzentration'
            : 'Sehr hohe CO₂-Konzentration';
    document.getElementById('liveRoomCO2').textContent =
      Number(value).toLocaleString('de-DE', { maximumFractionDigits: 0 });
    document.getElementById('liveRoomCO2Status').textContent =
      `${status} · ${formatLiveRoomTime(co2[co2.length - 1][0])}`;
    liveRoomCO2Chart = updateLiveRoomChart(
      liveRoomCO2Chart, 'liveRoomCO2Chart', co2, 'CO₂', '#9f9bd8', ' ppm', {
        min: 350,
        thresholds: [
          { value: 800, label: 'Frische Luft · 800 ppm', color: '#6fae94' },
          { value: 1000, label: 'Lüften · 1.000 ppm', color: '#d8bd83' },
          { value: 1400, label: 'Hoch · 1.400 ppm', color: '#c78278' },
        ],
        segment: {
          borderColor: context => context.p1.parsed.y < 800
            ? '#78b99b' : context.p1.parsed.y < 1000
              ? '#a6b891' : context.p1.parsed.y < 1400 ? '#d8bd83' : '#c78278',
        },
      });
  }

  if (humidity.length) {
    const value = humidity[humidity.length - 1][1];
    const status = value < 30 ? 'Sehr trocken'
      : value < 40 ? 'Eher trocken'
        : value <= 60 ? 'Im Komfortbereich'
          : value <= 70 ? 'Eher feucht' : 'Sehr feucht';
    document.getElementById('liveRoomHumidity').textContent =
      Number(value).toLocaleString('de-DE', { maximumFractionDigits: 0 });
    document.getElementById('liveRoomHumidityStatus').textContent =
      `${status} · ${formatLiveRoomTime(humidity[humidity.length - 1][0])}`;
    liveRoomHumidityChart = updateLiveRoomChart(
      liveRoomHumidityChart, 'liveRoomHumidityChart', humidity,
      'Relative Luftfeuchtigkeit', '#78b99b', ' %', {
        min: 0,
        max: 100,
        thresholds: [
          { value: 40, label: 'Komfortbereich · 40 %', color: '#789d8b' },
          { value: 60, label: 'Komfortbereich · 60 %', color: '#789d8b' },
        ],
      });
  }

  const latestValue = points => points.length ? points[points.length - 1][1] : null;
  const t = latestValue(temperature);
  const rh = latestValue(humidity);
  const co2Value = latestValue(co2);
  const score = comfortScoreInd(t, rh, co2Value);
  setLiveAnalysisMetric('liveAnalysisTemp', t, ' °C', 1);
  setLiveAnalysisMetric('liveAnalysisHumidity', rh, ' %', 0);
  setLiveAnalysisMetric('liveAnalysisCO2', co2Value, ' ppm', 0);
  document.getElementById('liveAnalysisTempDetail').textContent =
    t === null ? 'Keine Temperaturmessung'
      : t < 18 ? 'Unter dem Richtwert · 18 °C'
        : t <= 24 ? 'Im Behaglichkeitsbereich · 18–24 °C'
          : 'Über dem Richtwert · 24 °C';
  document.getElementById('liveAnalysisHumidityDetail').textContent =
    rh === null ? 'Keine Feuchtemessung'
      : rh < 40 ? 'Eher trocken · Ziel 40–60 %'
        : rh <= 60 ? 'Im Komfortbereich · 40–60 %'
          : 'Eher feucht · Ziel 40–60 %';
  document.getElementById('liveAnalysisCO2Detail').textContent =
    co2Value === null ? 'Keine CO₂-Messung'
      : co2Value < 800 ? 'Frische Luft · unter 800 ppm'
        : co2Value < 1000 ? 'Gut · unter 1.000 ppm'
          : co2Value < 1400 ? 'Lüften empfohlen'
            : 'Hoher Wert · Lüften empfohlen';
  document.getElementById('liveAnalysisIndex').textContent =
    score === null ? '— / 100' : `${Math.round(score)} / 100`;
  document.getElementById('liveAnalysisMeter').style.width =
    score === null ? '0%' : `${Math.max(0, Math.min(100, score))}%`;
  document.getElementById('liveAnalysisMeter').style.background =
    score === null ? '#547d9d' : score >= 70 ? '#78b99b'
      : score >= 40 ? '#d8bd83' : '#c78278';
  document.getElementById('liveAnalysisIndexDetail').textContent =
    score === null ? 'Noch zu wenige Messwerte für einen Index'
      : score >= 70 ? 'Günstige Kombination der Messwerte'
        : score >= 40 ? 'Einzelne Werte liegen außerhalb des Komfortbereichs'
          : 'Mehrere Werte liegen deutlich außerhalb des Komfortbereichs';
  const advice = co2Value !== null && co2Value >= 1000
    ? 'CO₂ ist erhöht. Kurzes Stoßlüften kann die Raumluft verbessern.'
    : rh !== null && rh > 60
      ? 'Die Luftfeuchtigkeit ist erhöht. Regelmäßiges Lüften und Beobachten hilft.'
      : rh !== null && rh < 40
        ? 'Die Luft ist eher trocken. Lüften Sie bedarfsgerecht und beobachten Sie den Verlauf.'
        : t !== null && t < 18
          ? 'Die Raumtemperatur liegt unter dem Behaglichkeitsbereich von 18–24 °C.'
          : t !== null && t > 24
            ? 'Die Raumtemperatur liegt über dem Behaglichkeitsbereich von 18–24 °C.'
            : score === null
              ? 'Noch nicht genügend Innenraum-Messwerte für eine verlässliche Übersicht.'
              : score >= 70
                ? 'Die verfügbaren Messwerte liegen überwiegend im Orientierungsbereich.'
                : 'Der Raumklima-Index ist niedrig. Prüfen Sie die einzelnen Messwerte und deren Verlauf.';
  document.getElementById('liveAnalysisSummary').textContent = advice;
  const lastTs = [temperature, humidity, co2]
    .filter(points => points.length)
    .reduce((latest, points) =>
      Math.max(latest, points[points.length - 1][0]), -Infinity);
  document.getElementById('liveAnalysisUpdated').textContent =
    Number.isFinite(lastTs) ? `Letzte Messung · ${formatLiveRoomTime(lastTs)}`
      : 'Keine Innenraum-Messwerte verfügbar';
}

function setLiveAnalysisMetric(id, value, unit, fractionDigits) {
  document.getElementById(id).textContent = value === null
    ? '—' : `${Number(value).toLocaleString('de-DE', {
      minimumFractionDigits: fractionDigits,
      maximumFractionDigits: fractionDigits,
    })}${unit}`;
}

function formatLiveRoomTime(ts) {
  return new Date(ts).toLocaleString('de-DE', {
    day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit',
  });
}

function getLiveRoomPoints(module, type, sensorName) {
  const pattern = type === 'temperature' ? /temp|temperatur/i
    : type === 'co2' ? /co.?2/i
      : type === 'humidity' ? /humidity|hum|feucht/i : null;
  const sensor = sensorName || PAYLOAD.sensors.find(name => {
    const unit = PAYLOAD.units[name] || '';
    return pattern?.test(name) ||
      (type === 'temperature' && /°\s*C/i.test(unit)) ||
      (type === 'co2' && /ppm/i.test(unit)) ||
      (type === 'humidity' && unit.trim() === '%');
  });
  return sensor ? (PAYLOAD.data[sensor]?.[module] || []) : [];
}

function liveMetricStatus(type, value) {
  if (type === 'temperature') return value < 18 ? 'Unter dem Behaglichkeitsbereich · 18 °C'
    : value <= 24 ? 'Im Behaglichkeitsbereich · 18–24 °C'
      : 'Über dem Behaglichkeitsbereich · 24 °C';
  if (type === 'co2') return value < 800 ? 'Frische Luft · unter 800 ppm'
    : value < 1000 ? 'Gut · unter 1.000 ppm'
      : value < 1400 ? 'Lüften empfohlen'
        : 'Hoher Wert · Lüften empfohlen';
  if (type === 'humidity') return value < 40 ? 'Eher trocken · Ziel 40–60 %'
    : value <= 60 ? 'Im Komfortbereich · 40–60 %'
      : 'Eher feucht · Ziel 40–60 %';
  return '';
}

function updateLiveSlideChart(slide, points, page) {
  const index = livePages.indexOf(page);
  const canvas = slide.querySelector('canvas');
  if (!canvas || !points.length) return;
  const now = points[points.length - 1][0];
  const visible = points.filter(([ts]) => ts >= now - LIVE_ROOM_WINDOW_MS);
  const data = visible.map(([x, y]) => ({ x, y }));
  const value = Number(points[points.length - 1][1]);
  slide.querySelector('[data-live-value]').textContent = value.toLocaleString(
    'de-DE', { maximumFractionDigits: page.type === 'temperature' ? 1 : 0 });
  slide.querySelector('[data-live-updated]').textContent =
    `Letzte Messung · ${formatLiveRoomTime(now)}`;
  const guidance = slide.querySelector('[data-live-guidance]');
  guidance.textContent = liveMetricStatus(page.type, value);
  const thresholds = page.type === 'temperature'
    ? [{ value: 20, label: '20 °C', color: '#d8bd83' }]
    : page.type === 'co2'
      ? [
        { value: 800, label: 'Frische Luft · 800 ppm', color: '#78b99b' },
        { value: 1000, label: 'Lüften · 1.000 ppm', color: '#d8bd83' },
        { value: 1400, label: 'Hoch · 1.400 ppm', color: '#c78278' },
      ]
      : page.type === 'humidity'
        ? [
          { value: 40, label: 'Komfortbereich · 40 %', color: '#789d8b' },
          { value: 60, label: 'Komfortbereich · 60 %', color: '#789d8b' },
        ] : [];
  const datasets = [{
    label: page.label,
    data,
    borderColor: page.type === 'temperature' ? '#78bce4'
      : page.type === 'co2' ? '#9f9bd8'
        : page.type === 'humidity' ? '#78b99b' : '#78bce4',
    backgroundColor: page.type === 'temperature'
      ? 'rgba(77, 145, 190, .14)' : 'rgba(77, 145, 190, .08)',
    borderWidth: 3,
    pointRadius: 0,
    pointHitRadius: 12,
    tension: .2,
    fill: page.type === 'temperature',
  }, ...thresholds.map(threshold => ({
    label: threshold.label,
    data: [{ x: data[0].x, y: threshold.value }, { x: data[data.length - 1].x, y: threshold.value }],
    borderColor: threshold.color,
    borderWidth: 2,
    borderDash: [8, 7],
    pointRadius: 0,
    fill: false,
  }))];
  const unit = page.type === 'temperature' ? ' °C'
    : page.type === 'co2' ? ' ppm'
      : page.type === 'humidity' ? ' %' : ` ${PAYLOAD.units[page.sensor] || ''}`;
  const config = {
    type: 'line',
    data: { datasets },
    options: {
      animation: { duration: 350 },
      maintainAspectRatio: false,
      normalized: true,
      parsing: false,
      interaction: { intersect: false, mode: 'index' },
      plugins: {
        legend: { labels: { color: '#91abc4', usePointStyle: true, boxWidth: 10, padding: 18 } },
        tooltip: {
          backgroundColor: '#10253b',
          borderColor: '#294763',
          borderWidth: 1,
          titleColor: '#b7d8ee',
          bodyColor: '#a9c9e8',
          callbacks: {
            label: context => ` ${context.dataset.label}: ${context.parsed.y.toLocaleString('de-DE', { maximumFractionDigits: 1 })}${unit}`,
          },
        },
      },
      scales: {
        x: {
          type: 'time', min: now - LIVE_ROOM_WINDOW_MS, max: now,
          grid: { color: 'rgba(101, 139, 173, .12)' },
          border: { color: '#294763' },
          ticks: { color: '#7898b6', maxTicksLimit: 8, maxRotation: 0 },
        },
        y: {
          ...(page.type === 'humidity' ? { min: 0, max: 100 } : {}),
          ...(page.type === 'co2' ? { min: 350 } : {}),
          suggestedMin: page.type === 'temperature'
            ? Math.min(16, ...visible.map(([, point]) => point - 1)) : undefined,
          suggestedMax: page.type === 'temperature'
            ? Math.max(24, ...visible.map(([, point]) => point + 1)) : undefined,
          grid: {
            color: context => thresholds.some(threshold =>
              Math.abs(context.tick.value - threshold.value) < .001)
              ? 'rgba(216, 189, 131, .28)' : 'rgba(101, 139, 173, .12)',
          },
          border: { color: '#294763' },
          ticks: {
            color: '#7898b6',
            callback: tick => `${Number(tick).toLocaleString('de-DE', { maximumFractionDigits: 0 })}${unit}`,
          },
        },
      },
    },
  };
  if (liveCharts[index]) {
    liveCharts[index].data = config.data;
    liveCharts[index].options = config.options;
    liveCharts[index].update();
  } else {
    liveCharts[index] = new Chart(canvas.getContext('2d'), config);
  }
}

function updateLiveAnalysis(slide, module) {
  const temperature = getLiveRoomPoints(module, 'temperature');
  const humidity = getLiveRoomPoints(module, 'humidity');
  const co2 = getLiveRoomPoints(module, 'co2');
  const latest = points => points.length ? Number(points[points.length - 1][1]) : null;
  const t = latest(temperature), rh = latest(humidity), c = latest(co2);
  const score = comfortScoreInd(t, rh, c);
  const setMetric = (name, value, unit, digits) => {
    slide.querySelector(`[data-metric="${name}"]`).textContent =
      value === null ? '—' : `${value.toLocaleString('de-DE', {
        minimumFractionDigits: digits, maximumFractionDigits: digits,
      })}${unit}`;
  };
  setMetric('temperature', t, ' °C', 1);
  setMetric('humidity', rh, ' %', 0);
  setMetric('co2', c, ' ppm', 0);
  setMetric('score', score === null ? null : Math.round(score), ' / 100', 0);
  slide.querySelector('[data-metric="meter"]').style.width =
    score === null ? '0%' : `${Math.max(0, Math.min(100, score))}%`;
  slide.querySelector('[data-metric="meter"]').style.background =
    score === null ? '#547d9d' : score >= 70 ? '#78b99b' : score >= 40 ? '#d8bd83' : '#c78278';
  slide.querySelector('[data-detail="temperature"]').textContent =
    t === null ? 'Kein Sensor' : liveMetricStatus('temperature', t);
  slide.querySelector('[data-detail="humidity"]').textContent =
    rh === null ? 'Kein Sensor' : liveMetricStatus('humidity', rh);
  slide.querySelector('[data-detail="co2"]').textContent =
    c === null ? 'Kein Sensor' : liveMetricStatus('co2', c);
  slide.querySelector('[data-detail="score"]').textContent =
    score === null ? 'Noch zu wenige Messwerte für einen Index'
      : score >= 70 ? 'Günstige Kombination der Messwerte'
        : score >= 40 ? 'Einzelne Werte außerhalb des Orientierungsbereichs'
          : 'Mehrere Werte deutlich außerhalb des Orientierungsbereichs';
  const summary = c !== null && c >= 1000 ? 'CO₂ ist erhöht. Kurzes Stoßlüften kann die Raumluft verbessern.'
    : rh !== null && rh > 60 ? 'Die Luftfeuchtigkeit ist erhöht.'
      : rh !== null && rh < 40 ? 'Die Luft ist eher trocken.'
        : t !== null && (t < 18 || t > 24) ? 'Die Temperatur liegt außerhalb des Behaglichkeitsbereichs von 18–24 °C.'
          : score === null ? 'Noch nicht genügend Innenraum-Messwerte für eine Übersicht.'
            : score >= 70 ? 'Die verfügbaren Messwerte liegen überwiegend im Orientierungsbereich.'
              : 'Prüfen Sie die einzelnen Messwerte und deren Verlauf.';
  slide.querySelector('[data-metric="summary"]').textContent = summary;
  const times = [temperature, humidity, co2].filter(points => points.length)
    .map(points => points[points.length - 1][0]);
  slide.querySelector('[data-metric="updated"]').textContent = times.length
    ? `Letzte Messung · ${formatLiveRoomTime(Math.max(...times))}` : 'Keine Messwerte verfügbar';
}

const LIVE_CO2_KEY = 'netatmo-live-compare-co2';
let liveCo2Overlay = (() => { try { return localStorage.getItem(LIVE_CO2_KEY) === '1'; } catch (error) { return false; } })();
document.addEventListener('click', event => {
  if (!event.target.closest('[data-co2-toggle]')) return;
  liveCo2Overlay = !liveCo2Overlay;
  try { localStorage.setItem(LIVE_CO2_KEY, liveCo2Overlay ? '1' : '0'); } catch (error) { /* egal */ }
  refreshLiveRoomTemperature();
});

function updateLiveComparison(slide, page) {
  const co2On = page.metric === 'temperature' && liveCo2Overlay;
  const co2Button = slide.querySelector('[data-co2-toggle]');
  if (co2Button) {
    co2Button.classList.toggle('active', co2On);
    co2Button.textContent = co2On ? 'CO₂ ausblenden' : 'CO₂ einblenden';
    co2Button.setAttribute('aria-pressed', String(co2On));
  }
  const comparisonValues = slide.querySelector('[data-comparison-values]');
  const series = liveSettings.rooms.map((module, index) => ({
    module,
    points: getLiveRoomPoints(module, page.metric, page.sensor),
    color: PAYLOAD.colors[module] || MODULE_COLORS_LIVE[index % MODULE_COLORS_LIVE.length],
  })).filter(item => item.points.length);
  comparisonValues.replaceChildren();
  const allPoints = series.flatMap(item => item.points);
  const lock = slide.querySelector('[data-live-lock]');
  lock.hidden = allPoints.length > 0;
  if (!allPoints.length) {
    lock.textContent = PAYLOAD.locked_enc
      ? 'Bitte zuerst die Innenraumdaten auf einer Raumseite entsperren.'
      : 'Für die ausgewählten Räume sind keine Messwerte dieser Art im Export enthalten.';
    slide.querySelector('[data-live-updated]').textContent = 'Keine Messwerte verfügbar';
    if (liveCharts[livePages.indexOf(page)]) {
      liveCharts[livePages.indexOf(page)].destroy();
      delete liveCharts[livePages.indexOf(page)];
    }
    return;
  }
  const latestTs = Math.max(...series.map(item => item.points[item.points.length - 1][0]));
  const unit = page.metric === 'temperature' ? '°C'
    : page.metric === 'co2' ? 'ppm'
      : page.metric === 'humidity' ? '%' : PAYLOAD.units[page.sensor] || '';
  const datasets = series.map(item => {
    const latestValue = item.points[item.points.length - 1][1];
    const reading = document.createElement('div');
    reading.className = 'live-comparison-value';
    reading.style.setProperty('--room-color', item.color);
    const roomLabel = document.createElement('span');
    roomLabel.textContent = item.module;
    const valueLabel = document.createElement('strong');
    valueLabel.textContent =
      `${Number(latestValue).toLocaleString('de-DE', { maximumFractionDigits: 1 })} ${unit}`;
    if (co2On) {
      const co2Points = getLiveRoomPoints(item.module, 'co2');
      if (co2Points.length) {
        valueLabel.textContent += ` · ${Number(co2Points[co2Points.length - 1][1])
          .toLocaleString('de-DE', { maximumFractionDigits: 0 })} ppm`;
      }
    }
    reading.append(roomLabel, valueLabel);
    comparisonValues.appendChild(reading);
    return {
      label: item.module,
      data: item.points
        .filter(([ts]) => ts >= latestTs - LIVE_ROOM_WINDOW_MS)
        .map(([x, y]) => ({ x, y })),
      borderColor: item.color,
      backgroundColor: `${item.color}22`,
      borderWidth: 3,
      pointRadius: 0,
      pointHitRadius: 12,
      tension: .2,
      fill: false,
    };
  });
  const thresholds = page.metric === 'temperature'
    ? [{ value: 20, label: '20 °C', color: '#d8bd83' }]
    : page.metric === 'co2'
      ? [
        { value: 800, label: 'Frische Luft · 800 ppm', color: '#78b99b' },
        { value: 1000, label: 'Lüften · 1.000 ppm', color: '#d8bd83' },
      ]
      : page.metric === 'humidity'
        ? [
          { value: 40, label: 'Komfortbereich · 40 %', color: '#789d8b' },
          { value: 60, label: 'Komfortbereich · 60 %', color: '#789d8b' },
        ] : [];
  const chartPoints = series.flatMap(item => item.points
    .filter(([ts]) => ts >= latestTs - LIVE_ROOM_WINDOW_MS));
  if (co2On) {
    series.forEach(item => {
      const co2Points = getLiveRoomPoints(item.module, 'co2')
        .filter(([ts]) => ts >= latestTs - LIVE_ROOM_WINDOW_MS);
      if (!co2Points.length) return;
      datasets.push({
        label: `${item.module} · CO₂`,
        data: co2Points.map(([x, y]) => ({ x, y })),
        yAxisID: 'y2',
        unitLabel: 'ppm',
        borderColor: item.color,
        borderWidth: 2,
        borderDash: [3, 5],
        pointRadius: 0,
        pointHitRadius: 12,
        tension: .2,
        fill: false,
      });
    });
  }
  thresholds.forEach(threshold => datasets.push({
    label: threshold.label,
    data: [
      { x: latestTs - LIVE_ROOM_WINDOW_MS, y: threshold.value },
      { x: latestTs, y: threshold.value },
    ],
    borderColor: threshold.color,
    borderWidth: 2,
    borderDash: [8, 7],
    pointRadius: 0,
    fill: false,
  }));
  const config = {
    type: 'line',
    data: { datasets },
    options: {
      animation: { duration: 350 },
      maintainAspectRatio: false,
      normalized: true,
      parsing: false,
      interaction: { intersect: false, mode: 'index' },
      plugins: {
        legend: { labels: { color: '#91abc4', usePointStyle: true, boxWidth: 10, padding: 18 } },
        tooltip: {
          backgroundColor: '#10253b',
          borderColor: '#294763',
          borderWidth: 1,
          titleColor: '#b7d8ee',
          bodyColor: '#a9c9e8',
          callbacks: {
            label: context => ` ${context.dataset.label}: ${context.parsed.y.toLocaleString('de-DE', { maximumFractionDigits: 1 })} ${context.dataset.unitLabel || unit}`,
          },
        },
      },
      scales: {
        x: {
          type: 'time',
          min: latestTs - LIVE_ROOM_WINDOW_MS,
          max: latestTs,
          grid: { color: 'rgba(101, 139, 173, .12)' },
          border: { color: '#294763' },
          ticks: { color: '#7898b6', maxTicksLimit: 8, maxRotation: 0 },
        },
        ...(co2On ? {
          y2: {
            position: 'right', min: 350,
            grid: { drawOnChartArea: false },
            border: { color: '#d8bd83' },
            ticks: {
              color: '#d8bd83',
              callback: tick => `${Number(tick).toLocaleString('de-DE', { maximumFractionDigits: 0 })} ppm`,
            },
          },
        } : {}),
        y: {
          ...(page.metric === 'humidity' ? { min: 0, max: 100 } : {}),
          ...(page.metric === 'co2' ? { min: 350 } : {}),
          ...(page.metric === 'temperature' && chartPoints.length ? {
            suggestedMin: Math.min(16, ...chartPoints.map(([, value]) => value - 1)),
            suggestedMax: Math.max(24, ...chartPoints.map(([, value]) => value + 1)),
          } : {}),
          grid: {
            color: context => thresholds.some(threshold =>
              Math.abs(context.tick.value - threshold.value) < .001)
              ? 'rgba(216, 189, 131, .28)' : 'rgba(101, 139, 173, .12)',
          },
          border: { color: '#294763' },
          ticks: {
            color: '#7898b6',
            callback: tick => `${Number(tick).toLocaleString('de-DE', { maximumFractionDigits: 0 })} ${unit}`,
          },
        },
      },
    },
  };
  const chartIndex = livePages.indexOf(page);
  if (liveCharts[chartIndex]) {
    liveCharts[chartIndex].data = config.data;
    liveCharts[chartIndex].options = config.options;
    liveCharts[chartIndex].update();
  } else {
    liveCharts[chartIndex] = new Chart(
      slide.querySelector('canvas').getContext('2d'), config);
  }
  slide.querySelector('[data-live-updated]').textContent =
    `Letzte Messung · ${formatLiveRoomTime(latestTs)}`;
}

const MODULE_COLORS_LIVE = [
  '#78bce4', '#78b99b', '#d8bd83', '#9f9bd8', '#c78278', '#8fb6cf',
];

function refreshLiveRoomTemperature() {
  livePages.forEach((page, index) => {
    const slide = document.getElementById(`live-slide-${index}`);
    if (!slide) return;
    if (page.type === 'overview') { updateOverviewValues(slide); updateOverviewAstro(slide, true); return; }
    if (page.type === 'world') { return; }
    if (page.type === 'heating') { updateHeatingSlide(slide, page); return; }
    const lock = slide.querySelector('[data-live-lock]');
    if (page.type === 'compare' ||
        (page.type === 'sensor' && page.module === 'Alle Räume')) {
      updateLiveComparison(slide, page);
      return;
    }
    if (page.type === 'analysis') {
      const series = ['temperature', 'humidity', 'co2']
        .map(type => getLiveRoomPoints(page.module, type));
      const available = series.some(points => points.length);
      const isLocked = PAYLOAD.locked_modules?.includes(page.module) && !available;
      lock.hidden = !isLocked;
      if (isLocked && !PAYLOAD.locked_enc) {
        lock.textContent = 'Innenraumdaten sind in diesem Export nicht enthalten. Bitte mit eingerichtetem Innenraum-Passwort neu exportieren.';
      }
      updateLiveAnalysis(slide, page.module);
      return;
    }
    const points = getLiveRoomPoints(page.module, page.type, page.sensor);
    const isLocked = PAYLOAD.locked_modules?.includes(page.module) && !points.length;
    lock.hidden = !isLocked && Boolean(points.length);
    if (points.length) {
      updateLiveSlideChart(slide, points, page);
    } else {
      slide.querySelector('[data-live-value]').textContent = '—';
      slide.querySelector('[data-live-updated]').textContent =
        isLocked ? 'Innenraumdaten gesperrt' : 'Für dieses Modul keine Messwerte verfügbar';
      slide.querySelector('[data-live-guidance]').textContent = '';
      if (lock && !isLocked) {
        lock.textContent = 'Für dieses Modul sind in den Daten keine Messwerte dieser Art enthalten.';
      } else if (lock && !PAYLOAD.locked_enc) {
        lock.textContent = 'Innenraumdaten sind in diesem Export nicht enthalten. Bitte mit eingerichtetem Innenraum-Passwort neu exportieren.';
      }
    }
  });
}

function refreshLiveRoomMetrics() {
  refreshLiveRoomTemperature();
}

/* ── Get date bounds from data ── */
function getDateBounds() {
  let mn = Infinity, mx = -Infinity;
  FLAT.forEach(d => { if(d.ts<mn) mn=d.ts; if(d.ts>mx) mx=d.ts; });
  return { min: new Date(mn).toISOString().slice(0,10), max: new Date(mx).toISOString().slice(0,10) };
}

function getDefaultSelection() {
  const outdoorRe = /outdoor|outside|außen|aussen|draußen|draussen|garten|balkon|terrasse|external|extern/i;
  const tempRe = /temperature|temperatur|temp/i;
  const temperatureSensors = PAYLOAD.sensors.filter(s => tempRe.test(s) || /°?\s*C/i.test(PAYLOAD.units[s] || ''));
  const hasPoints = (module, sensor) => !!(PAYLOAD.data[sensor]?.[module]?.length);
  const sensors = temperatureSensors.length ? temperatureSensors : PAYLOAD.sensors;
  const moduleCandidates = PAYLOAD.modules.filter(m => sensors.some(s => hasPoints(m, s)));
  const outdoorModules = PAYLOAD.modules.filter(m => outdoorRe.test(m) && sensors.some(s => hasPoints(m, s)));
  const modules = outdoorModules.length ? outdoorModules : moduleCandidates;
  const selectedSensors = sensors.filter(s => modules.some(m => hasPoints(m, s)));
  const selectedModules = modules.filter(m => selectedSensors.some(s => hasPoints(m, s)));

  return {
    modules: new Set(selectedModules.length ? selectedModules : PAYLOAD.modules.slice(0, 1)),
    sensors: new Set(selectedSensors.length ? selectedSensors : PAYLOAD.sensors.slice(0, 1)),
  };
}

function applyDefaultSelection() {
  const defaults = getDefaultSelection();
  selModules = defaults.modules;
  selSensors = defaults.sensors;
  setAggMode('raw');
}

/* ── Chips ── */
function buildChips(containerId, items, selSet, colorMap) {
  const el = document.getElementById(containerId);
  el.innerHTML = '';
  items.forEach((item, i) => {
    const color = colorMap ? colorMap[item] : PAYLOAD.colors[item] || '#58a6ff';
    const chip  = document.createElement('div');
    chip.className = 'chip' + (selSet.has(item) ? '' : ' off');
    chip.style.borderColor = color;
    chip.style.color       = color;
    chip.textContent       = item;
    chip.onclick = () => {
      if (selSet.has(item)) { selSet.delete(item); chip.classList.add('off'); }
      else                  { selSet.add(item);    chip.classList.remove('off'); }
      applyFilters();
    };
    el.appendChild(chip);
  });
}

function setAggMode(mode) {
  aggMode = mode;
  document.querySelectorAll('.agg-btn').forEach(b => b.classList.toggle('active', b.dataset.mode === mode));
}

function setAgg(btn) {
  if (!btn.dataset.mode) return;
  setAggMode(btn.dataset.mode);
}

function isTemperatureSensor(sensor, unit) {
  return /°?\s*C/i.test(unit || PAYLOAD.units[sensor] || '') || /temp|temperatur|temperature/i.test(sensor);
}

function renderFavoriteThresholdCard(container, days, years, cfg) {
  const yearIndex = Object.fromEntries(years.map((year, index) => [year, index]));
  const countFor = threshold => {
    const counts = years.map(() => 0);
    days.forEach(day => {
      if (cfg.match(day, threshold)) counts[yearIndex[day.year]]++;
    });
    return counts;
  };
  const countBetween = (a, b) => {
    const lo = Math.min(a, b), hi = Math.max(a, b);
    const counts = years.map(() => 0);
    if (lo === hi) return counts;
    days.forEach(day => {
      const value = cfg.value(day);
      if (value > lo && value <= hi) counts[yearIndex[day.year]]++;
    });
    return counts;
  };
  const topOf = counts => counts.reduce(
    (best, value, index) => value > best.value ? { year: years[index], value } : best,
    { year: years[0], value: counts[0] || 0 });
  const fmtT = value => value.toLocaleString('de-DE', {maximumFractionDigits:1});

  const card = document.createElement('div');
  card.className = 'chart-card';
  card.innerHTML = `
    <div class="chart-header"><h2>${cfg.title}</h2><span class="unit-badge">Tage / Jahr</span></div>
    <div class="thr-slider-row">
      <label for="${cfg.sliderId}">${cfg.sliderLabel}</label>
      <input type="range" id="${cfg.sliderId}" min="${cfg.min}" max="${cfg.max}" step="${cfg.step}" value="${cfg.threshold}">
      <span class="thr-val" id="${cfg.valueId}">${cfg.formatLabel(cfg.threshold)}</span>
    </div>
    <div class="thr-slider-row compare-row">
      <label for="${cfg.compareToggleId}"><input type="checkbox" id="${cfg.compareToggleId}" ${cfg.compareEnabled ? 'checked' : ''}> Vergleich</label>
      <input type="range" id="${cfg.compareSliderId}" min="${cfg.min}" max="${cfg.max}" step="${cfg.step}" value="${cfg.compareThreshold}">
      <span class="thr-val compare" id="${cfg.compareValueId}">${cfg.formatLabel(cfg.compareThreshold)}</span>
    </div>
    <div class="insight-pills" id="${cfg.insightId}"></div>
    <div class="chart-wrap tall"><canvas id="${cfg.chartId}"></canvas></div>
    <div class="chart-hint">${cfg.hint}</div>`;
  container.appendChild(card);

  const slider = document.getElementById(cfg.sliderId);
  const compareToggle = document.getElementById(cfg.compareToggleId);
  const compareSlider = document.getElementById(cfg.compareSliderId);
  const valueEl = document.getElementById(cfg.valueId);
  const compareValueEl = document.getElementById(cfg.compareValueId);
  const insightEl = document.getElementById(cfg.insightId);

  const chart = new Chart(document.getElementById(cfg.chartId).getContext('2d'), {
    type: 'bar',
    data: {
      labels: years,
      datasets: [
        { label: cfg.formatLabel(cfg.threshold), data: countFor(cfg.threshold), backgroundColor: cfg.color + 'aa', borderColor: cfg.color, borderWidth: 1 },
        { type: 'line', label: cfg.formatLabel(cfg.compareThreshold), data: countFor(cfg.compareThreshold), borderColor: cfg.compareColor, backgroundColor: cfg.compareColor + '22', borderWidth: 2, borderDash: [6, 4], pointRadius: 3, tension: 0.25, hidden: !cfg.compareEnabled },
      ],
    },
    options: {
      responsive: true, maintainAspectRatio: false, interaction: { mode: 'index', intersect: false },
      scales: {
        x: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
        y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' }, beginAtZero: true, title: { display: true, text: 'Tage / Jahr', color: '#8b949e' } },
      },
      plugins: {
        legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10 } },
        tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1, titleColor: '#e6edf3', bodyColor: '#8b949e', callbacks: { label: ctx => ` ${ctx.dataset.label}: ${ctx.parsed.y} Tage` } },
      },
    },
  });
  chartInstances[cfg.chartKey] = chart;

  const updateInsights = () => {
    const threshold = +slider.value;
    const compareThreshold = +compareSlider.value;
    const top = topOf(countFor(threshold));
    const parts = [`<span class="insight-pill ${cfg.kind}"><b>${top.year}</b> stärkstes Jahr: ${top.value} Tage</span>`];
    if (compareToggle.checked) {
      const betweenTop = topOf(countBetween(threshold, compareThreshold));
      const lo = fmtT(Math.min(threshold, compareThreshold));
      const hi = fmtT(Math.max(threshold, compareThreshold));
      parts.push(`<span class="insight-pill"><b>${betweenTop.year}</b> zwischen ${lo} und ${hi} °C: ${betweenTop.value} Tage</span>`);
    }
    insightEl.innerHTML = parts.join('');
  };

  const updateChart = () => {
    const threshold = +slider.value;
    const compareThreshold = +compareSlider.value;
    cfg.setThreshold(threshold);
    cfg.setCompareThreshold(compareThreshold);
    cfg.setCompareEnabled(compareToggle.checked);
    valueEl.textContent = cfg.formatLabel(threshold);
    compareValueEl.textContent = cfg.formatLabel(compareThreshold);
    chart.data.datasets[0].label = cfg.formatLabel(threshold);
    chart.data.datasets[0].data = countFor(threshold);
    chart.data.datasets[1].label = cfg.formatLabel(compareThreshold);
    chart.data.datasets[1].data = countFor(compareThreshold);
    chart.data.datasets[1].hidden = !compareToggle.checked;
    updateInsights();
    chart.update('none');
  };

  slider.addEventListener('input', updateChart);
  compareSlider.addEventListener('input', updateChart);
  compareToggle.addEventListener('change', updateChart);
  updateInsights();
}

/* ── Rekord-Rangliste (Top-N Tage, Balken nach Jahr eingefärbt) ── */
function renderRecordRankingCard(container, daily, cfg) {
  const yearOf = r => new Date(r.ts).getFullYear();
  const ranked = daily
    .map(r => ({ ts: r.ts, module: r.module, v: cfg.pickValue(r) }))
    .sort((a, b) => cfg.sortDesc ? b.v - a.v : a.v - b.v)
    .slice(0, cfg.topN);
  if (!ranked.length) return;

  const currentYear = Math.max(...daily.map(yearOf));
  const top10 = ranked.slice(0, 10);
  const placesCurrent = ranked.filter(r => yearOf(r) === currentYear).length;
  const top10Current = top10.filter(r => yearOf(r) === currentYear).length;
  const yearCounts = {};
  ranked.forEach(r => { const y = yearOf(r); yearCounts[y] = (yearCounts[y] || 0) + 1; });
  const sortedYears = Object.keys(yearCounts).map(Number).sort((a, b) => a - b);
  const otherYears = sortedYears.filter(y => y !== currentYear);
  const fmtNum = n => n.toLocaleString('de-DE', {maximumFractionDigits:1});

  const card = document.createElement('div');
  card.className = 'chart-card';
  card.innerHTML = `
    <div class="chart-header"><h2>${cfg.title}</h2><span class="unit-badge">${cfg.unit}</span></div>
    <div class="rank-stats">
      <div class="rank-stat"><div class="label">Plätze von ${currentYear}</div><div class="value">${placesCurrent}<span class="unit">/${ranked.length}</span></div></div>
      <div class="rank-stat"><div class="label">${cfg.recordLabel}</div><div class="value">${fmtNum(ranked[0].v)}<span class="unit">${cfg.unit}</span></div></div>
      <div class="rank-stat"><div class="label">Top 10</div><div class="value">${top10Current}<span class="unit">/10</span></div></div>
      <div class="rank-stat"><div class="label">Jahre in der Liste</div><div class="value">${sortedYears.length}</div></div>
    </div>
    <div class="rank-legend">
      <span><span class="swatch" style="background:${cfg.color}"></span>${currentYear} — ${placesCurrent} Einträge</span>
      ${otherYears.length ? `<span><span class="swatch" style="background:${cfg.otherColor}"></span>${otherYears.join(', ')} — ${ranked.length - placesCurrent} Einträge</span>` : ''}
    </div>
    <div class="chart-wrap tall"><canvas id="${cfg.chartId}"></canvas></div>
    <div class="rank-year-badges">
      ${sortedYears.map(y => `<div class="rank-year-badge${y === currentYear ? ' current' : ''}"><span class="y">${y}</span>${yearCounts[y]}</div>`).join('')}
    </div>
    <div class="chart-hint">${cfg.hint}</div>`;
  container.appendChild(card);

  const labels = ranked.map(r => fmtDate(r.ts));
  const values = ranked.map(r => r.v);
  const colors = ranked.map(r => yearOf(r) === currentYear ? cfg.color : cfg.otherColor);
  const axisMin = Math.floor(Math.min(...values) / 5) * 5;

  const chart = new Chart(document.getElementById(cfg.chartId).getContext('2d'), {
    type: 'bar',
    data: { labels, datasets: [{ data: values, backgroundColor: colors, borderRadius: 3, barThickness: 14 }] },
    options: {
      indexAxis: 'y',
      responsive: true, maintainAspectRatio: false,
      scales: {
        x: { min: axisMin, grid: { color: '#30363d' }, ticks: { color: '#8b949e', callback: v => v + (cfg.unit ? ' ' + cfg.unit : '') } },
        y: { grid: { display: false }, ticks: { color: '#8b949e' } },
      },
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
          titleColor: '#e6edf3', bodyColor: '#8b949e',
          callbacks: { label: ctx => ` ${fmt(ctx.parsed.x, cfg.unit)}` },
        },
        datalabels: {
          anchor: 'end', align: 'right', color: '#e6edf3', font: { size: 10, weight: '600' },
          formatter: v => fmtNum(v) + ' ' + cfg.unit,
        },
      },
    },
    plugins: [ChartDataLabels],
  });
  chartInstances[cfg.chartKey] = chart;
}

/* ── Tagesextrema-Chart (Min/Max + Tropennächte/Hitzetage) ── */
function renderDailyExtremes(container, raw, sensor, unit, prefix) {
  if (!isTemperatureSensor(sensor, unit) || !raw.length) return;

  const modules = [...selModules].filter(m => raw.some(d => d.module === m));
  if (!modules.length) return;

  const allTs = raw.map(d => d.ts);
  const dataMaxTs = arrMax(allTs);
  const dataMinTs = arrMin(allTs);

  const chartId  = `dexChart_${prefix}`;
  const rangeId  = `dexRange_${prefix}`;
  let extrChart  = null;
  let curDays    = 30;

  // Build daily {ts, module, min, max} from raw, filtered by tsFrom
  function buildDaily(tsFrom) {
    const map = {};
    raw.forEach(d => {
      if (!selModules.has(d.module) || d.ts < tsFrom) return;
      const dt  = new Date(d.ts);
      const key = `${d.module}|${dt.getFullYear()}-${dt.getMonth()}-${dt.getDate()}`;
      const bkt = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate()).getTime();
      if (!map[key]) map[key] = { ts: bkt, module: d.module, min: d.value, max: d.value };
      else { if (d.value < map[key].min) map[key].min = d.value; if (d.value > map[key].max) map[key].max = d.value; }
    });
    return Object.values(map).sort((a, b) => a.ts - b.ts);
  }

  function buildDatasets(days) {
    const tsFrom = days === 0 ? dataMinTs : dataMaxTs - days * 86400000;
    const daily  = buildDaily(tsFrom);
    const ds     = [];
    modules.forEach(mod => {
      const color = PAYLOAD.colors[mod] || '#58a6ff';
      const md    = daily.filter(d => d.module === mod);
      if (!md.length) return;
      const sfx   = modules.length > 1 ? ` (${mod})` : '';

      // Min/Max-Linien ohne Band-Füllung (Füllung übernehmen die Schwellwert-Flächen unten)
      ds.push({ label: `Tmin${sfx}`, data: md.map(d => ({ x: d.ts, y: Math.round(d.min*10)/10 })),
        borderColor: '#58a6ff', backgroundColor: 'transparent', borderWidth: 1.8,
        pointRadius: 0, pointHoverRadius: 4, tension: 0.3, fill: false, order: 4 });
      ds.push({ label: `Tmax${sfx}`, data: md.map(d => ({ x: d.ts, y: Math.round(d.max*10)/10 })),
        borderColor: '#f85149', backgroundColor: 'transparent', borderWidth: 1.8,
        pointRadius: 0, pointHoverRadius: 4, tension: 0.3, fill: false, order: 4 });

      // Rote Fläche: Hitzetage – Bereich zwischen Tmax-Linie und 30°C, nur wo Tmax > 30°C
      ds.push({ label: `Hitzefläche${sfx}`, data: md.map(d => ({ x: d.ts, y: Math.max(Math.round(d.max*10)/10, 30) })),
        borderWidth: 0, pointRadius: 0, backgroundColor: 'rgba(248,81,73,0.45)',
        fill: { value: 30 }, tension: 0.3, order: 10 });

      // Rote Fläche: Tropennächte – Bereich zwischen Tmin-Linie und 20°C, nur wo Tmin > 20°C
      ds.push({ label: `Tropenfläche${sfx}`, data: md.map(d => ({ x: d.ts, y: Math.max(Math.round(d.min*10)/10, 20) })),
        borderWidth: 0, pointRadius: 0, backgroundColor: 'rgba(248,81,73,0.45)',
        fill: { value: 20 }, tension: 0.3, order: 10 });

      // Tropical night markers on min line
      const tropPts = md.filter(d => d.min > 20).map(d => ({ x: d.ts, y: Math.round(d.min*10)/10 }));
      if (tropPts.length) ds.push({
        label: `🌴 Tropennacht Tmin>20°C${sfx}`, data: tropPts, type: 'scatter',
        backgroundColor: '#bc8cff', borderColor: '#fff', borderWidth: 1.2,
        pointRadius: 6, pointHoverRadius: 8, showLine: false, order: 1 });

      // Heat day markers on max line
      const heatPts = md.filter(d => d.max > 30).map(d => ({ x: d.ts, y: Math.round(d.max*10)/10 }));
      if (heatPts.length) ds.push({
        label: `☀️ Hitzetag Tmax>30°C${sfx}`, data: heatPts, type: 'scatter',
        backgroundColor: '#f59e0b', borderColor: '#fff', borderWidth: 1.2,
        pointRadius: 6, pointHoverRadius: 8, showLine: false, order: 1 });
    });
    return ds;
  }

  function buildOrUpdate(days) {
    const datasets = buildDatasets(days);
    if (extrChart) { extrChart.data.datasets = datasets; extrChart.update('none'); return; }
    const ctx = document.getElementById(chartId).getContext('2d');
    extrChart = new Chart(ctx, {
      type: 'line',
      data: { datasets },
      options: {
        responsive: true, maintainAspectRatio: false, parsing: false, normalized: true,
        interaction: { mode: 'index', intersect: false },
        scales: {
          x: { type: 'time',
               time: { tooltipFormat: 'dd.MM.yyyy', displayFormats: { day:'dd.MM', week:'dd.MM.yy', month:'MMM yy' } },
               grid: { color:'#30363d' }, ticks: { color:'#8b949e', maxTicksLimit:10 } },
          y: { grid: { color:'#30363d' },
               ticks: { color:'#8b949e', callback: v => v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') } },
        },
        plugins: {
          legend: { labels: { color:'#e6edf3', boxWidth:12, padding:12,
            // hide raw Tmin/Tmax lines + threshold fill helper datasets from legend, keep marker layers
            filter: it => !/^(Tmin|Tmax|Hitzefläche|Tropenfläche)/.test(it.text) } },
          tooltip: {
            backgroundColor:'#161b22', borderColor:'#30363d', borderWidth:1,
            titleColor:'#e6edf3', bodyColor:'#8b949e',
            callbacks: { label: ctx => {
              const lbl = ctx.dataset.label || '';
              if (/^(Hitzefläche|Tropenfläche)/.test(lbl)) return null;
              const v = ctx.parsed.y;
              if (v === undefined || v === null) return null;
              return ` ${lbl}: ${v.toLocaleString('de-DE',{maximumFractionDigits:1})} ${unit}`;
            }},
          },
          zoom: { zoom:{wheel:{enabled:true},pinch:{enabled:true},mode:'x'}, pan:{enabled:true,mode:'x'} },
        },
      },
    });
    document.getElementById(chartId).addEventListener('dblclick', () => extrChart?.resetZoom());
  }

  // Build info pills (counts)
  function buildPills(days) {
    const tsFrom = days === 0 ? dataMinTs : dataMaxTs - days * 86400000;
    const daily  = buildDaily(tsFrom);
    const trop   = daily.filter(d => d.min > 20).length;
    const heat   = daily.filter(d => d.max > 30).length;
    const frost  = daily.filter(d => d.min < 0).length;
    const parts  = [];
    if (heat)  parts.push(`<span class="insight-pill hot"><b>${heat}</b> Hitzetag${heat!==1?'e':''} (Tmax&gt;30°C)</span>`);
    if (trop)  parts.push(`<span class="insight-pill trop"><b>${trop}</b> Tropennacht${trop!==1?'e':''} (Tmin&gt;20°C)</span>`);
    if (frost) parts.push(`<span class="insight-pill"><b>${frost}</b> Frosttag${frost!==1?'e':''} (Tmin&lt;0°C)</span>`);
    const el = document.getElementById(`dexPills_${prefix}`);
    if (el) el.innerHTML = parts.join('') || '<span class="insight-pill">Keine Extremtage im gewählten Zeitraum</span>';
  }

  const card = document.createElement('div');
  card.className = 'chart-card';
  card.innerHTML = `
    <div class="chart-header">
      <h2>🌡️ Tagesextrema – Min / Max</h2>
      <span class="unit-badge">${unit}</span>
    </div>
    <div style="display:flex;align-items:center;gap:8px;margin-bottom:6px;flex-wrap:wrap;">
      <span style="color:var(--muted);font-size:12px;">Zeitraum:</span>
      <div style="display:flex;gap:4px;" id="${rangeId}">
        <button class="preset-btn" data-days="7">7T</button>
        <button class="preset-btn" data-days="14">14T</button>
        <button class="preset-btn active-range" data-days="30">30T</button>
        <button class="preset-btn" data-days="60">60T</button>
        <button class="preset-btn" data-days="90">90T</button>
        <button class="preset-btn" data-days="365">1J</button>
        <button class="preset-btn" data-days="0">Alles</button>
      </div>
      <span style="color:var(--muted);font-size:11px;margin-left:4px;">
        <span style="display:inline-block;width:9px;height:9px;border-radius:50%;background:#f59e0b;margin-right:3px;"></span>Hitzetag &gt;30°C
        &nbsp;
        <span style="display:inline-block;width:9px;height:9px;border-radius:50%;background:#bc8cff;margin-right:3px;"></span>Tropennacht &gt;20°C
        &nbsp;
        <span style="display:inline-block;width:26px;height:3px;background:#f85149;margin-right:3px;vertical-align:middle;"></span>Tmax
        &nbsp;
        <span style="display:inline-block;width:26px;height:3px;background:#58a6ff;margin-right:3px;vertical-align:middle;"></span>Tmin
      </span>
    </div>
    <div class="insight-pills" id="dexPills_${prefix}"></div>
    <div class="chart-wrap tall"><canvas id="${chartId}"></canvas></div>
    <div class="chart-hint">Scrollen zum Zoomen · Ziehen zum Verschieben · Doppelklick zum Zurücksetzen</div>`;
  container.appendChild(card);

  document.getElementById(rangeId).addEventListener('click', e => {
    const btn = e.target.closest('.preset-btn');
    if (!btn) return;
    curDays = +btn.dataset.days;
    document.querySelectorAll(`#${rangeId} .preset-btn`).forEach(b =>
      b.classList.toggle('active-range', b === btn));
    buildOrUpdate(curDays);
    buildPills(curDays);
  });

  buildOrUpdate(curDays);
  buildPills(curDays);
  // Register destroy handle so main chart cleanup works
  chartInstances[`dex_${prefix}`] = { destroy() { if (extrChart) { extrChart.destroy(); extrChart = null; } }, canvas: null };
}

function renderTemperatureFavorites(container, raw, sensor, unit, prefix) {
  if (!isTemperatureSensor(sensor, unit)) return;
  const dayMap = {};
  raw.forEach(d => {
    const dt = new Date(d.ts);
    const key = `${dt.getFullYear()}-${dt.getMonth()}-${dt.getDate()}`;
    if (!dayMap[key]) dayMap[key] = { year: dt.getFullYear(), min: d.value, max: d.value };
    else {
      if (d.value < dayMap[key].min) dayMap[key].min = d.value;
      if (d.value > dayMap[key].max) dayMap[key].max = d.value;
    }
  });
  const days = Object.values(dayMap);
  const years = [...new Set(days.map(d => d.year))].sort((a,b) => a-b);
  if (!days.length || !years.length) return;

  renderFavoriteThresholdCard(container, days, years, {
    kind: 'trop', chartKey: `fav_${prefix}_trop`, title: '🌴 Tropennächte – Nächte mit Tmin über Schwellwert',
    sliderId: `favTropSlider_${prefix}`, valueId: `favTropVal_${prefix}`, compareToggleId: `favTropCompare_${prefix}`,
    compareSliderId: `favTropCompareSlider_${prefix}`, compareValueId: `favTropCompareVal_${prefix}`, insightId: `favTropInsight_${prefix}`, chartId: `favTropChart_${prefix}`,
    sliderLabel: 'Schwellwert (Tmin >):', color: '#bc8cff', compareColor: '#58a6ff', min: 12, max: 25, step: 0.5,
    threshold: favTropThreshold, compareThreshold: favTropCompareThreshold, compareEnabled: favTropCompareEnabled,
    formatLabel: t => `Tmin > ${t.toLocaleString('de-DE', {maximumFractionDigits:1})} °C`,
    match: (d, t) => d.min > t, value: d => d.min,
    setThreshold: t => { favTropThreshold = t; }, setCompareThreshold: t => { favTropCompareThreshold = t; }, setCompareEnabled: v => { favTropCompareEnabled = v; },
    hint: 'Balken = aktiver Grenzwert. Gestrichelte Linie = Vergleichswert. Der Hinweis zeigt, welches Jahr beim aktuellen Wert und im Bereich zwischen beiden Reglern am stärksten heraussticht.',
  });

  renderFavoriteThresholdCard(container, days, years, {
    kind: 'hot', chartKey: `fav_${prefix}_hot`, title: '☀️ Heiße Tage – Tage mit Tmax über Schwellwert',
    sliderId: `favHotSlider_${prefix}`, valueId: `favHotVal_${prefix}`, compareToggleId: `favHotCompare_${prefix}`,
    compareSliderId: `favHotCompareSlider_${prefix}`, compareValueId: `favHotCompareVal_${prefix}`, insightId: `favHotInsight_${prefix}`, chartId: `favHotChart_${prefix}`,
    sliderLabel: 'Schwellwert (Tmax >):', color: '#f85149', compareColor: '#f0e442', min: 20, max: 38, step: 0.5,
    threshold: favHotThreshold, compareThreshold: favHotCompareThreshold, compareEnabled: favHotCompareEnabled,
    formatLabel: t => `Tmax > ${t.toLocaleString('de-DE', {maximumFractionDigits:1})} °C`,
    match: (d, t) => d.max > t, value: d => d.max,
    setThreshold: t => { favHotThreshold = t; }, setCompareThreshold: t => { favHotCompareThreshold = t; }, setCompareEnabled: v => { favHotCompareEnabled = v; },
    hint: 'Balken = aktiver Grenzwert. Gestrichelte Linie = Vergleichswert. Der Bereich zwischen beiden Reglern zeigt, welches Jahr besonders viele Tage in genau dieser Temperaturzone hatte.',
  });

  const dailyAgg = aggregateMinAvgMax(raw, 'daily');
  renderRecordRankingCard(container, dailyAgg, {
    chartKey: `rank_${prefix}_hot`, chartId: `rankHotChart_${prefix}`,
    title: '🔥 Rekord-Rangliste – Höchstwerte', unit, topN: 50,
    color: '#f85149', otherColor: '#30363d', sortDesc: true,
    recordLabel: 'Höchstwert der Reihe', pickValue: r => r.max,
    hint: 'Top 50 Tageshöchstwerte der gesamten Messreihe (nicht klimatologisch). Rot = aktuelles Jahr, grau = frühere Jahre.',
  });
  renderRecordRankingCard(container, dailyAgg, {
    chartKey: `rank_${prefix}_cold`, chartId: `rankColdChart_${prefix}`,
    title: '🥶 Rekord-Rangliste – Tiefstwerte', unit, topN: 50,
    color: '#58a6ff', otherColor: '#30363d', sortDesc: false,
    recordLabel: 'Tiefstwert der Reihe', pickValue: r => r.min,
    hint: 'Top 50 Tagestiefstwerte der gesamten Messreihe (nicht klimatologisch). Blau = aktuelles Jahr, grau = frühere Jahre.',
  });
}

/* ── Charts ── */
function renderCharts(filtered) {
  const container = document.getElementById('chartsContainer');

  // Destroy old charts
  Object.values(chartInstances).forEach(c => c.destroy());
  chartInstances = {};
  container.innerHTML = '';

  const sensors = [...selSensors].filter(s => filtered.some(d => d.sensor === s));
  if (sensors.length === 0) {
    container.innerHTML = '<div class="no-data">Keine Daten für die gewählten Filter.</div>';
    return;
  }

  sensors.forEach((sensor, sensorIndex) => {
    const sData = filtered.filter(d => d.sensor === sensor);
    const unit  = sData[0]?.unit || '';
    const modules = [...selModules].filter(m => sData.some(d => d.module === m));
    const canvasId = `chart_${sensorIndex}`;

    const card = document.createElement('div');
    card.className = 'chart-card';
    card.innerHTML = `
      <div class="chart-header">
        <h2>${sensor}</h2>
        <span class="unit-badge">${unit}</span>
      </div>
      <div class="chart-wrap"><canvas id="${canvasId}"></canvas></div>
      <div class="chart-hint">Scrollen zum Zoomen · Ziehen zum Verschieben · Doppelklick zum Zurücksetzen</div>`;
    container.appendChild(card);

    const datasets = modules.map(module => {
      const pts = sData
        .filter(d => d.module === module)
        .map(d => ({ x: d.ts, y: d.value }))
        .sort((a,b) => a.x - b.x);
      const color = PAYLOAD.colors[module] || '#58a6ff';
      return {
        label: module,
        data: pts,
        borderColor: color,
        backgroundColor: color + '22',
        borderWidth: aggMode === 'daily' ? 2 : 1.5,
        pointRadius: aggMode === 'daily' || pts.length === 1 ? 3 : 0,
        pointHoverRadius: 5,
        spanGaps: true,
        tension: 0.3,
        fill: modules.length === 1,
      };
    });

    const ctx = document.getElementById(canvasId).getContext('2d');
    chartInstances[sensor] = new Chart(ctx, {
      type: 'line',
      data: { datasets },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        parsing: false,
        normalized: true,
        animation: { duration: 400 },
        interaction: { mode: 'index', intersect: false },
        scales: {
          x: {
            type: 'time',
            time: { tooltipFormat: 'dd.MM.yyyy HH:mm', displayFormats: { hour:'dd.MM HH:mm', day:'dd.MM.yy', week:'dd.MM.yy', month:'MMM yy' } },
            grid: { color: '#30363d' },
            ticks: { color: '#8b949e', maxTicksLimit: 8 },
          },
          y: {
            grid: { color: '#30363d' },
            ticks: { color: '#8b949e',
              callback: v => v.toLocaleString('de-DE', {maximumFractionDigits:1}) + (unit?' '+unit:'') },
          },
        },
        plugins: {
          legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 14 } },
          tooltip: {
            backgroundColor: '#161b22',
            borderColor: '#30363d',
            borderWidth: 1,
            titleColor: '#e6edf3',
            bodyColor: '#8b949e',
            callbacks: {
              label: ctx => ` ${ctx.dataset.label}: ${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}`,
            },
          },
          zoom: {
            zoom: { wheel: { enabled: true }, pinch: { enabled: true }, mode: 'x' },
            pan:  { enabled: true, mode: 'x' },
          },
          decimation: {
            enabled: aggMode === 'raw',
            algorithm: 'min-max',
          },
        },
      },
    });

    // Doppelklick → Reset Zoom
    document.getElementById(canvasId).addEventListener('dblclick', () => {
      chartInstances[sensor]?.resetZoom();
    });

    if (isTemperatureSensor(sensor, unit)) {
      const rawForSensor = lastFilteredRaw.filter(d => d.sensor === sensor && selModules.has(d.module));
      renderDailyExtremes(container, rawForSensor, sensor, unit, sensorIndex);
      renderTemperatureFavorites(container, rawForSensor, sensor, unit, sensorIndex);
    }
  });

  requestAnimationFrame(() => {
    requestAnimationFrame(() => {
      Object.values(chartInstances).forEach(chart => {
        if (chart?.canvas?.isConnected) chart.resize();
      });
    });
  });
}

/* ── View switching & presets ── */
let currentView = 'charts';
let lastFiltered = [];
let lastFilteredRaw = [];

function switchView(btn) {
  currentView = btn.dataset.view;
  document.querySelectorAll('.tab').forEach(t => t.classList.toggle('active', t === btn));
  ['charts','records','trends','longterm','compare','climate','extremes','indoor'].forEach(v =>
    document.getElementById('view-' + v).classList.toggle('hidden', v !== currentView));
  renderCurrentView();
}

function setPreset(days) {
  const bounds = getDateBounds();
  if (days === 0) {
    document.getElementById('dateFrom').value = bounds.min;
  } else {
    const max = new Date(bounds.max);
    const from = new Date(max.getTime() - days * 86400000);
    const fromIso = from.toISOString().slice(0,10);
    document.getElementById('dateFrom').value = fromIso < bounds.min ? bounds.min : fromIso;
  }
  document.getElementById('dateTo').value = bounds.max;
  applyFilters();
}

/* ── Linear regression (least squares) on [{ts,value}] ── */
function linearRegression(pts) {
  const n = pts.length;
  if (n < 2) return null;
  let sx=0, sy=0, sxx=0, sxy=0;
  const t0 = pts[0].ts;
  pts.forEach(p => {
    const x = (p.ts - t0) / 86400000; // days
    const y = p.value;
    sx += x; sy += y; sxx += x*x; sxy += x*y;
  });
  const denom = n*sxx - sx*sx;
  if (denom === 0) return null;
  const slope = (n*sxy - sx*sy) / denom;        // per day
  const intercept = (sy - slope*sx) / n;
  return { slope, intercept, t0, slopePerYear: slope * 365.25 };
}

/* Moving average over already-sorted [{ts,value}] */
function movingAverage(pts, windowDays) {
  if (!pts.length) return [];
  const w = windowDays * 86400000;
  const out = [];
  let lo = 0, sum = 0;
  for (let i=0; i<pts.length; i++) {
    sum += pts[i].value;
    while (pts[i].ts - pts[lo].ts > w) { sum -= pts[lo].value; lo++; }
    out.push({ x: pts[i].ts, y: sum / (i - lo + 1) });
  }
  return out;
}

/* ── Records & Tops ── */
function renderRecords(raw) {
  const container = document.getElementById('recordsContainer');
  container.innerHTML = '';
  const sensors = [...selSensors].filter(s => raw.some(d => d.sensor === s));
  if (!sensors.length) { container.innerHTML = '<div class="no-data">Keine Daten.</div>'; return; }

  const grid = document.createElement('div');
  grid.className = 'records-grid';
  container.appendChild(grid);

  sensors.forEach(sensor => {
    const sData = raw.filter(d => d.sensor === sensor);
    const unit = sData[0]?.unit || '';

    // Top 20 highest / lowest – ein Rekord pro Tag (Tagesmax / Tagesmin)
    const daily = aggregateMinAvgMax(sData, 'daily');
    const top = [...daily].sort((a,b) => b.max - a.max).slice(0, 20);
    const bot = [...daily].sort((a,b) => a.min - b.min).slice(0, 20);

    // Daily extremes (kurzliste)
    const hottestDay  = [...daily].sort((a,b) => b.max - a.max).slice(0, 5);
    const coldestDay  = [...daily].sort((a,b) => a.min - b.min).slice(0, 5);

    // Monthly extremes (avg)
    const monthly = aggregateMinAvgMax(sData, 'monthly');
    const bestMonths  = [...monthly].sort((a,b) => b.avg - a.avg).slice(0, 5);
    const worstMonths = [...monthly].sort((a,b) => a.avg - b.avg).slice(0, 5);

    // Yearly stats
    const yearly = aggregateMinAvgMax(sData, 'yearly');

    const card = document.createElement('div');
    card.className = 'rec-card';
    card.innerHTML = `
      <h3>${sensor} <span class="badge">${unit}</span></h3>
      <table class="rec-table">
        <tr><th colspan="3">🔥 Top 20 Höchstwerte (Tagesmax, 1 Eintrag/Tag)</th></tr>
        <tr><th>Tag</th><th>Modul</th><th style="text-align:right">Tagesmax</th></tr>
        ${top.map(r => `<tr><td>${fmtDay(r.ts)}</td><td>${r.module}</td><td class="val max">${fmt(r.max, unit)}</td></tr>`).join('')}
      </table>
      <table class="rec-table" style="margin-top:12px">
        <tr><th colspan="3">❄️ Top 20 Tiefstwerte (Tagesmin, 1 Eintrag/Tag)</th></tr>
        <tr><th>Tag</th><th>Modul</th><th style="text-align:right">Tagesmin</th></tr>
        ${bot.map(r => `<tr><td>${fmtDay(r.ts)}</td><td>${r.module}</td><td class="val min">${fmt(r.min, unit)}</td></tr>`).join('')}
      </table>
      <table class="rec-table" style="margin-top:12px">
        <tr><th colspan="4">☀️ Heisseste Tage (Tagesmax)</th></tr>
        <tr><th>Tag</th><th>Modul</th><th style="text-align:right">Max</th><th style="text-align:right">Mittel</th></tr>
        ${hottestDay.map(r => `<tr><td>${fmtDay(r.ts)}</td><td>${r.module}</td><td class="val max">${fmt(r.max, unit)}</td><td class="val">${fmt(r.avg, unit)}</td></tr>`).join('')}
      </table>
      <table class="rec-table" style="margin-top:12px">
        <tr><th colspan="4">❄️ Kälteste Tage (Tagesmin)</th></tr>
        <tr><th>Tag</th><th>Modul</th><th style="text-align:right">Min</th><th style="text-align:right">Mittel</th></tr>
        ${coldestDay.map(r => `<tr><td>${fmtDay(r.ts)}</td><td>${r.module}</td><td class="val min">${fmt(r.min, unit)}</td><td class="val">${fmt(r.avg, unit)}</td></tr>`).join('')}
      </table>
      <table class="rec-table" style="margin-top:12px">
        <tr><th colspan="3">📅 Wärmste Monate (Ø)</th></tr>
        <tr><th>Monat</th><th>Modul</th><th style="text-align:right">Ø</th></tr>
        ${bestMonths.map(r => `<tr><td>${fmtMonth(r.ts)}</td><td>${r.module}</td><td class="val max">${fmt(r.avg, unit)}</td></tr>`).join('')}
      </table>
      <table class="rec-table" style="margin-top:12px">
        <tr><th colspan="3">❄️ Kälteste Monate (Ø)</th></tr>
        <tr><th>Monat</th><th>Modul</th><th style="text-align:right">Ø</th></tr>
        ${worstMonths.map(r => `<tr><td>${fmtMonth(r.ts)}</td><td>${r.module}</td><td class="val min">${fmt(r.avg, unit)}</td></tr>`).join('')}
      </table>
      <table class="rec-table" style="margin-top:12px">
        <tr><th colspan="5">📊 Jahresübersicht</th></tr>
        <tr><th>Jahr</th><th>Modul</th><th style="text-align:right">Min</th><th style="text-align:right">Ø</th><th style="text-align:right">Max</th></tr>
        ${yearly.map(r => `<tr><td>${new Date(r.ts).getFullYear()}</td><td>${r.module}</td><td class="val min">${fmt(r.min,unit)}</td><td class="val">${fmt(r.avg,unit)}</td><td class="val max">${fmt(r.max,unit)}</td></tr>`).join('')}
      </table>`;
    grid.appendChild(card);
  });
}

/* ── Trends ── */
let trendCharts = {};
let trendWindow = 30;
let trendSensor = null;
let yoyYears = null;  // Set<number> of selected years for YoY (null = all)

function renderTrends(raw) {
  const container = document.getElementById('trendsContainer');
  Object.values(trendCharts).forEach(c => c.destroy());
  trendCharts = {};
  container.innerHTML = '';

  const sensors = [...selSensors].filter(s => raw.some(d => d.sensor === s));
  if (!sensors.length) { container.innerHTML = '<div class="no-data">Keine Daten.</div>'; return; }
  if (!trendSensor || !sensors.includes(trendSensor)) trendSensor = sensors[0];

  // Controls
  const ctrl = document.createElement('div');
  ctrl.className = 'trend-controls';
  ctrl.innerHTML = `
    <label>Sensor:</label>
    <select id="trendSensorSel">${sensors.map(s => `<option ${s===trendSensor?'selected':''}>${s}</option>`).join('')}</select>
    <label>Gleitender Mittelwert:</label>
    <select id="trendWinSel">
      <option value="7"${trendWindow===7?' selected':''}>7 Tage</option>
      <option value="30"${trendWindow===30?' selected':''}>30 Tage</option>
      <option value="90"${trendWindow===90?' selected':''}>90 Tage</option>
      <option value="365"${trendWindow===365?' selected':''}>365 Tage</option>
    </select>`;
  container.appendChild(ctrl);
  ctrl.querySelector('#trendSensorSel').onchange = e => { trendSensor = e.target.value; renderTrends(raw); };
  ctrl.querySelector('#trendWinSel').onchange    = e => { trendWindow = +e.target.value; renderTrends(raw); };

  const sData = raw.filter(d => d.sensor === trendSensor);
  const unit  = sData[0]?.unit || '';
  const modules = [...selModules].filter(m => sData.some(d => d.module === m));

  // ----- Card 1: daily mean + moving avg + regression -----
  const card1 = document.createElement('div');
  card1.className = 'chart-card';
  card1.innerHTML = `
    <div class="chart-header"><h2>${trendSensor} – Tagesmittel, ${trendWindow}-Tage-Mittel, lineare Regression</h2>
      <span class="unit-badge">${unit}</span></div>
    <div class="chart-wrap tall"><canvas id="trendChart"></canvas></div>
    <div class="trend-info" id="trendInfo"></div>`;
  container.appendChild(card1);

  const datasets = [];
  const infoEl = card1.querySelector('#trendInfo');
  modules.forEach((module, mi) => {
    const color = PAYLOAD.colors[module] || '#58a6ff';
    const daily = aggregateData(sData.filter(d => d.module === module), 'daily')
      .map(d => ({ ts: d.ts, value: d.value }));
    if (!daily.length) return;

    datasets.push({
      label: `${module} (Tag Ø)`, data: daily.map(d => ({x: d.ts, y: d.value})),
      borderColor: color + '66', backgroundColor: 'transparent',
      borderWidth: 1, pointRadius: 0, tension: 0.2,
    });
    const ma = movingAverage(daily, trendWindow);
    datasets.push({
      label: `${module} (Ø ${trendWindow}T)`, data: ma,
      borderColor: color, backgroundColor: 'transparent',
      borderWidth: 2.5, pointRadius: 0, tension: 0.3,
    });
    const reg = linearRegression(daily);
    if (reg) {
      const x1 = daily[0].ts, x2 = daily[daily.length-1].ts;
      const y1 = reg.intercept;
      const y2 = reg.intercept + reg.slope * ((x2 - reg.t0) / 86400000);
      datasets.push({
        label: `${module} Trend`, data: [{x:x1,y:y1},{x:x2,y:y2}],
        borderColor: color, backgroundColor: 'transparent',
        borderWidth: 1.5, borderDash:[6,4], pointRadius:0,
      });
      const sign = reg.slopePerYear >= 0 ? '↗️' : '↘️';
      const cls  = reg.slopePerYear >= 0 ? 'up' : 'down';
      const pill = document.createElement('span');
      pill.className = 'pill ' + cls;
      pill.innerHTML = `${sign} <b>${module}</b>: ${reg.slopePerYear >= 0 ? '+' : ''}${reg.slopePerYear.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}/Jahr`;
      infoEl.appendChild(pill);
    }
  });

  trendCharts.trend = new Chart(document.getElementById('trendChart').getContext('2d'), {
    type: 'line', data: { datasets },
    options: commonChartOpts(unit, true),
  });

  // ----- Card 2: Year-over-Year overlay -----
  // Build day-of-year buckets per (module, year)
  const card2 = document.createElement('div');
  card2.className = 'chart-card';
  card2.innerHTML = `
    <div class="chart-header"><h2>${trendSensor} – Jahresvergleich (Year-over-Year)</h2>
      <span class="unit-badge">${unit}</span></div>
    <div id="yoyYearChips" class="year-chips"></div>
    <div class="chart-wrap tall"><canvas id="yoyChart"></canvas></div>
    <div class="chart-hint">Tagesmittel über alle gewählten Module, je Jahr eine Linie. X-Achse: Tag im Jahr.</div>`;
  container.appendChild(card2);

  const dailyAll = aggregateData(sData, 'daily');
  const byYear = {};
  dailyAll.forEach(d => {
    const dt = new Date(d.ts);
    const y = dt.getFullYear();
    // synthetic date in year 2000 (leap) so DOY aligns
    const synth = new Date(2000, dt.getMonth(), dt.getDate()).getTime();
    if (!byYear[y]) byYear[y] = {};
    if (!byYear[y][synth]) byYear[y][synth] = [];
    byYear[y][synth].push(d.value);
  });
  const years = Object.keys(byYear).map(Number).sort();
  const palette = ['#58a6ff','#3fb950','#d29922','#f85149','#bc8cff','#ff7b72','#39c5cf','#ffa657','#7ee787','#f0883e'];
  const yearColor = {};
  years.forEach((y, i) => { yearColor[y] = palette[i % palette.length]; });

  // Initialise / sync year selection: default = all years
  if (!yoyYears) yoyYears = new Set(years);
  else {
    // drop years that no longer exist in current data
    [...yoyYears].forEach(y => { if (!years.includes(y)) yoyYears.delete(y); });
    // if filter wiped out everything, fall back to all
    if (!yoyYears.size) yoyYears = new Set(years);
  }

  // Render year-chip selector
  const chipsEl = document.getElementById('yoyYearChips');
  const renderChips = () => {
    chipsEl.innerHTML =
      `<span class="label">Jahre:</span>` +
      years.map(y => {
        const active = yoyYears.has(y);
        return `<button class="year-chip${active?' active':''}" data-year="${y}">`
             + `<span class="swatch" style="background:${yearColor[y]}"></span>${y}</button>`;
      }).join('') +
      `<button class="link-btn" data-act="all">Alle</button>` +
      `<button class="link-btn" data-act="none">Keine</button>` +
      `<button class="link-btn" data-act="last2">Letzte 2</button>` +
      `<button class="link-btn" data-act="last5">Letzte 5</button>`;
  };
  renderChips();
  chipsEl.addEventListener('click', e => {
    const chip = e.target.closest('.year-chip');
    const link = e.target.closest('.link-btn');
    if (chip) {
      const y = +chip.dataset.year;
      if (yoyYears.has(y)) yoyYears.delete(y); else yoyYears.add(y);
      if (!yoyYears.size) yoyYears.add(y); // never empty
    } else if (link) {
      const act = link.dataset.act;
      if (act === 'all')   yoyYears = new Set(years);
      if (act === 'none')  yoyYears = new Set([years[years.length-1]]);
      if (act === 'last2') yoyYears = new Set(years.slice(-2));
      if (act === 'last5') yoyYears = new Set(years.slice(-5));
    } else return;
    renderChips();
    rebuildYoyChart();
  });

  const buildYoyDatasets = () => years.filter(y => yoyYears.has(y)).map(y => {
    const pts = Object.entries(byYear[y])
      .map(([x, vs]) => ({ x: +x, y: vs.reduce((a,b)=>a+b,0)/vs.length }))
      .sort((a,b)=>a.x-b.x);
    return {
      label: String(y), data: pts,
      borderColor: yearColor[y],
      backgroundColor: 'transparent', borderWidth: 1.8,
      pointRadius: 0, tension: 0.25,
    };
  });

  const rebuildYoyChart = () => {
    if (trendCharts.yoy) { trendCharts.yoy.data.datasets = buildYoyDatasets(); trendCharts.yoy.update(); }
  };

  trendCharts.yoy = new Chart(document.getElementById('yoyChart').getContext('2d'), {
    type: 'line', data: { datasets: buildYoyDatasets() },
    options: {
      responsive: true, maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      scales: {
        x: { type: 'time',
             time: { tooltipFormat: 'dd.MM', displayFormats: { day:'dd.MM', month:'MMM' }, unit: 'month' },
             grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
        y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e',
             callback: v => v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') } },
      },
      plugins: {
        legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10 } },
        tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                   titleColor: '#e6edf3', bodyColor: '#8b949e',
                   callbacks: { label: ctx => ` ${ctx.dataset.label}: ${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}` } },
      },
    },
  });

  // ----- Card 3: Tagesprofil (24h) -----
  const card3 = document.createElement('div');
  card3.className = 'chart-card';
  card3.innerHTML = `
    <div class="chart-header"><h2>${trendSensor} – Tagesprofil (Ø nach Stunde)</h2>
      <span class="unit-badge">${unit}</span></div>
    <div class="chart-wrap"><canvas id="hourChart"></canvas></div>
    <div class="chart-hint">Mittelwert ± Standardabweichung über alle Tage des gewählten Zeitraums.</div>`;
  container.appendChild(card3);

  const hourDatasets = [];
  modules.forEach(module => {
    const color = PAYLOAD.colors[module] || '#58a6ff';
    const byHour = Array.from({length:24}, () => []);
    sData.filter(d => d.module === module).forEach(d => {
      byHour[new Date(d.ts).getHours()].push(d.value);
    });
    const means = byHour.map(vs => vs.length ? vs.reduce((a,b)=>a+b,0)/vs.length : null);
    const stds  = byHour.map(vs => {
      if (!vs.length) return 0;
      const m = vs.reduce((a,b)=>a+b,0)/vs.length;
      return Math.sqrt(vs.reduce((s,v)=>s+(v-m)*(v-m),0)/vs.length);
    });
    hourDatasets.push({
      label: module + ' Ø+σ', data: means.map((m,i) => m===null?null:m+stds[i]),
      borderColor: 'transparent', backgroundColor: color + '22',
      fill: '+1', pointRadius: 0, tension: 0.35, borderWidth: 0,
    });
    hourDatasets.push({
      label: module + ' Ø-σ', data: means.map((m,i) => m===null?null:m-stds[i]),
      borderColor: 'transparent', backgroundColor: 'transparent',
      fill: false, pointRadius: 0, tension: 0.35, borderWidth: 0,
    });
    hourDatasets.push({
      label: module + ' Ø', data: means,
      borderColor: color, backgroundColor: color,
      borderWidth: 2.5, pointRadius: 3, tension: 0.35, fill: false,
    });
  });
  trendCharts.hour = new Chart(document.getElementById('hourChart').getContext('2d'), {
    type: 'line',
    data: { labels: Array.from({length:24}, (_,i) => i.toString().padStart(2,'0')+':00'), datasets: hourDatasets },
    options: {
      responsive: true, maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      scales: {
        x: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
        y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e',
             callback: v => v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') } },
      },
      plugins: {
        legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10,
          filter: it => !it.text.endsWith('Ø+σ') && !it.text.endsWith('Ø-σ') } },
        tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                   titleColor: '#e6edf3', bodyColor: '#8b949e' },
      },
    },
  });

  // ----- Card 4: Wochenprofil (7 Tage) -----
  const card4 = document.createElement('div');
  card4.className = 'chart-card';
  card4.innerHTML = `
    <div class="chart-header"><h2>${trendSensor} – Wochenprofil (Ø nach Wochentag)</h2>
      <span class="unit-badge">${unit}</span></div>
    <div class="chart-wrap"><canvas id="weekChart"></canvas></div>`;
  container.appendChild(card4);

  const weekLabels = ['Mo','Di','Mi','Do','Fr','Sa','So'];
  const weekDatasets = modules.map(module => {
    const color = PAYLOAD.colors[module] || '#58a6ff';
    const byDow = Array.from({length:7}, () => []);
    sData.filter(d => d.module === module).forEach(d => {
      // Convert JS getDay (0=Sun..6=Sat) to Mo=0..So=6
      const dow = (new Date(d.ts).getDay() + 6) % 7;
      byDow[dow].push(d.value);
    });
    return {
      label: module,
      data: byDow.map(vs => vs.length ? Math.round(vs.reduce((a,b)=>a+b,0)/vs.length*100)/100 : null),
      backgroundColor: color + 'cc', borderColor: color, borderWidth: 1,
    };
  });
  trendCharts.week = new Chart(document.getElementById('weekChart').getContext('2d'), {
    type: 'bar',
    data: { labels: weekLabels, datasets: weekDatasets },
    options: {
      responsive: true, maintainAspectRatio: false,
      scales: {
        x: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
        y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e',
             callback: v => v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') } },
      },
      plugins: {
        legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10 } },
        tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                   titleColor: '#e6edf3', bodyColor: '#8b949e' },
      },
    },
  });
}
let longCharts = {};
function renderLongterm(raw) {
  const container = document.getElementById('longtermContainer');
  Object.values(longCharts).forEach(c => c.destroy());
  longCharts = {};
  container.innerHTML = '';

  const sensors = [...selSensors].filter(s => raw.some(d => d.sensor === s));
  if (!sensors.length) { container.innerHTML = '<div class="no-data">Keine Daten.</div>'; return; }

  const monthNames = ['Jan','Feb','Mär','Apr','Mai','Jun','Jul','Aug','Sep','Okt','Nov','Dez'];

  sensors.forEach(sensor => {
    const sData = raw.filter(d => d.sensor === sensor);
    const unit = sData[0]?.unit || '';

    // ---- Heatmap (year x month, mean of all selected modules) ----
    const monthly = aggregateMinAvgMax(
      sData.map(d => ({...d})), 'monthly');
    // Average across modules within the same year-month
    const ym = {};
    monthly.forEach(r => {
      const dt = new Date(r.ts);
      const k = `${dt.getFullYear()}-${dt.getMonth()}`;
      if (!ym[k]) ym[k] = { y: dt.getFullYear(), m: dt.getMonth(), vals: [] };
      ym[k].vals.push(r.avg);
    });
    const cells = Object.values(ym).map(c => ({...c, avg: c.vals.reduce((a,b)=>a+b,0)/c.vals.length }));
    if (!cells.length) return;
    const years = [...new Set(cells.map(c => c.y))].sort();
    const mn = Math.min(...cells.map(c => c.avg));
    const mx = Math.max(...cells.map(c => c.avg));

    let rowsHtml = '';
    years.forEach(yr => {
      let row = `<tr><td class="year-label">${yr}</td>`;
      for (let m = 0; m < 12; m++) {
        const c = cells.find(x => x.y === yr && x.m === m);
        if (!c) { row += `<td class="cell empty">–</td>`; }
        else {
          const t = (c.avg - mn) / (mx - mn || 1);
          row += `<td class="cell" style="background:${heatColor(t)}" title="${yr}-${m+1}: ${fmt(c.avg, unit)}">${c.avg.toLocaleString('de-DE',{maximumFractionDigits:1})}</td>`;
        }
      }
      row += '</tr>';
      rowsHtml += row;
    });

    const card = document.createElement('div');
    card.className = 'heatmap-card';
    card.innerHTML = `
      <div class="chart-header"><h2>${sensor} – Monatsmittel-Heatmap</h2>
        <span class="unit-badge">${unit}</span></div>
      <table class="heatmap">
        <tr><th></th>${monthNames.map(m => `<th>${m}</th>`).join('')}</tr>
        ${rowsHtml}
      </table>
      <div class="heatmap-legend">
        <span>${fmt(mn, unit)}</span>
        <span class="legend-bar"></span>
        <span>${fmt(mx, unit)}</span>
      </div>`;
    container.appendChild(card);

    // ---- Yearly bar chart (min/avg/max per year) ----
    const yearly = aggregateMinAvgMax(sData, 'yearly');
    // group modules together
    const ybar = {};
    yearly.forEach(r => {
      const yr = new Date(r.ts).getFullYear();
      if (!ybar[yr]) ybar[yr] = { min:[], avg:[], max:[] };
      ybar[yr].min.push(r.min); ybar[yr].avg.push(r.avg); ybar[yr].max.push(r.max);
    });
    const yrs = Object.keys(ybar).map(Number).sort();
    const mins = yrs.map(y => Math.min(...ybar[y].min));
    const avgs = yrs.map(y => ybar[y].avg.reduce((a,b)=>a+b,0)/ybar[y].avg.length);
    const maxs = yrs.map(y => Math.max(...ybar[y].max));

    const barCard = document.createElement('div');
    barCard.className = 'chart-card';
    const barId = `barChart_${sensor.replace(/[^a-z0-9]/gi,'')}`;
    barCard.innerHTML = `
      <div class="chart-header"><h2>${sensor} – Jahreswerte (Min / Ø / Max)</h2>
        <span class="unit-badge">${unit}</span></div>
      <div class="chart-wrap tall"><canvas id="${barId}"></canvas></div>`;
    container.appendChild(barCard);

    longCharts[sensor] = new Chart(document.getElementById(barId).getContext('2d'), {
      type: 'bar',
      data: {
        labels: yrs,
        datasets: [
          { label: 'Min', data: mins, backgroundColor: '#58a6ff99', borderColor:'#58a6ff', borderWidth:1 },
          { label: 'Ø',   data: avgs, backgroundColor: '#3fb95099', borderColor:'#3fb950', borderWidth:1 },
          { label: 'Max', data: maxs, backgroundColor: '#f8514999', borderColor:'#f85149', borderWidth:1 },
        ],
      },
      options: {
        responsive: true, maintainAspectRatio: false,
        scales: {
          x: { grid: { color:'#30363d' }, ticks: { color:'#8b949e' } },
          y: { grid: { color:'#30363d' }, ticks: { color:'#8b949e',
               callback: v => v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') } },
        },
        plugins: {
          legend: { labels: { color:'#e6edf3', boxWidth: 12, padding: 10 } },
          tooltip: { backgroundColor: '#161b22', borderColor:'#30363d', borderWidth: 1,
                     titleColor: '#e6edf3', bodyColor: '#8b949e',
                     callbacks: { label: ctx => ` ${ctx.dataset.label}: ${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}` } },
        },
      },
    });

    // ---- Histogramm (Werteverteilung) ----
    const vals = sData.map(d => d.value);
    const vmin = Math.min(...vals), vmax = Math.max(...vals);
    const binCount = 30;
    const binWidth = (vmax - vmin) / binCount || 1;
    const bins = Array.from({length: binCount}, () => 0);
    vals.forEach(v => {
      const i = Math.min(binCount - 1, Math.floor((v - vmin) / binWidth));
      bins[i]++;
    });
    const labels = Array.from({length: binCount}, (_, i) =>
      (vmin + i * binWidth).toLocaleString('de-DE', {maximumFractionDigits:1}));
    const histCard = document.createElement('div');
    histCard.className = 'chart-card';
    const histId = `hist_${sensor.replace(/[^a-z0-9]/gi,'')}`;
    histCard.innerHTML = `
      <div class="chart-header"><h2>${sensor} – Werteverteilung (Histogramm)</h2>
        <span class="unit-badge">${unit}</span></div>
      <div class="chart-wrap"><canvas id="${histId}"></canvas></div>
      <div class="chart-hint">n = ${vals.length.toLocaleString('de-DE')} · Bin-Breite ≈ ${binWidth.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}</div>`;
    container.appendChild(histCard);

    // Colored bars by bin position
    const histColors = bins.map((_, i) => heatColor(i / (binCount - 1)));
    longCharts[sensor + '_hist'] = new Chart(document.getElementById(histId).getContext('2d'), {
      type: 'bar',
      data: { labels, datasets: [{ label: 'Häufigkeit', data: bins,
              backgroundColor: histColors, borderWidth: 0 }] },
      options: {
        responsive: true, maintainAspectRatio: false,
        scales: {
          x: { grid: { color:'#30363d' }, ticks: { color:'#8b949e', maxTicksLimit: 12,
               callback: function(v) { return this.getLabelForValue(v) + ' ' + unit; } } },
          y: { grid: { color:'#30363d' }, ticks: { color:'#8b949e' }, title: { display: true, text: 'Anzahl', color: '#8b949e' } },
        },
        plugins: {
          legend: { display: false },
          tooltip: { backgroundColor: '#161b22', borderColor:'#30363d', borderWidth: 1,
                     titleColor: '#e6edf3', bodyColor: '#8b949e' },
        },
      },
    });
  });
}

/* ── Vergleich: Module gegeneinander ── */
let cmpCharts = {};
let cmpSensor = null, cmpModA = null, cmpModB = null;

function renderCompare(raw) {
  const container = document.getElementById('compareContainer');
  Object.values(cmpCharts).forEach(c => c.destroy());
  cmpCharts = {};
  container.innerHTML = '';

  const sensors = [...selSensors].filter(s => raw.some(d => d.sensor === s));
  if (!sensors.length) { container.innerHTML = '<div class="no-data">Keine Daten.</div>'; return; }
  if (!cmpSensor || !sensors.includes(cmpSensor)) cmpSensor = sensors[0];

  const sData = raw.filter(d => d.sensor === cmpSensor);
  const modules = [...new Set(sData.map(d => d.module))].sort();
  const unit = sData[0]?.unit || '';

  if (modules.length < 2) {
    container.innerHTML = `<div class="no-data">Für Sensor <b>${cmpSensor}</b> ist nur 1 Modul vorhanden. Vergleich benötigt mindestens 2 Module mit demselben Sensor.</div>`;
    return;
  }
  if (!cmpModA || !modules.includes(cmpModA)) cmpModA = modules[0];
  if (!cmpModB || !modules.includes(cmpModB) || cmpModB === cmpModA) cmpModB = modules.find(m => m !== cmpModA);

  // Controls
  const ctrl = document.createElement('div');
  ctrl.className = 'trend-controls';
  ctrl.innerHTML = `
    <label>Sensor:</label>
    <select id="cmpSensorSel">${sensors.map(s => `<option ${s===cmpSensor?'selected':''}>${s}</option>`).join('')}</select>
    <label>Modul A:</label>
    <select id="cmpASel">${modules.map(m => `<option ${m===cmpModA?'selected':''}>${m}</option>`).join('')}</select>
    <label>Modul B:</label>
    <select id="cmpBSel">${modules.map(m => `<option ${m===cmpModB?'selected':''}>${m}</option>`).join('')}</select>`;
  container.appendChild(ctrl);
  ctrl.querySelector('#cmpSensorSel').onchange = e => { cmpSensor = e.target.value; cmpModA = cmpModB = null; renderCompare(raw); };
  ctrl.querySelector('#cmpASel').onchange      = e => { cmpModA = e.target.value; renderCompare(raw); };
  ctrl.querySelector('#cmpBSel').onchange      = e => { cmpModB = e.target.value; renderCompare(raw); };

  const colA = PAYLOAD.colors[cmpModA] || '#58a6ff';
  const colB = PAYLOAD.colors[cmpModB] || '#f85149';

  // Align hourly buckets (so timestamps line up)
  const aHour = aggregateData(sData.filter(d => d.module === cmpModA), 'hourly');
  const bHour = aggregateData(sData.filter(d => d.module === cmpModB), 'hourly');
  const bMap = new Map(bHour.map(d => [d.ts, d.value]));
  const paired = aHour.filter(d => bMap.has(d.ts))
                      .map(d => ({ ts: d.ts, a: d.value, b: bMap.get(d.ts) }));

  if (!paired.length) {
    const warn = document.createElement('div');
    warn.className = 'no-data';
    warn.textContent = `Keine gemeinsamen Zeitstempel zwischen ${cmpModA} und ${cmpModB} im Zeitraum.`;
    container.appendChild(warn);
    return;
  }

  // ----- Stats: Pearson r + lineare Regression A→B -----
  const n = paired.length;
  let sa=0, sb=0, saa=0, sbb=0, sab=0;
  paired.forEach(p => { sa+=p.a; sb+=p.b; saa+=p.a*p.a; sbb+=p.b*p.b; sab+=p.a*p.b; });
  const ma = sa/n, mb = sb/n;
  const cov = sab/n - ma*mb;
  const va  = saa/n - ma*ma;
  const vb  = sbb/n - mb*mb;
  const r = cov / (Math.sqrt(va*vb) || 1);
  const slope = cov / (va || 1);
  const intercept = mb - slope*ma;

  // Deltas
  const deltas = paired.map(p => p.a - p.b);
  const meanDelta = deltas.reduce((a,b)=>a+b,0)/n;
  const maxDelta  = Math.max(...deltas);
  const minDelta  = Math.min(...deltas);

  // Info pills
  const info = document.createElement('div');
  info.className = 'trend-info';
  info.innerHTML = `
    <span class="pill">📊 n = <b>${n.toLocaleString('de-DE')}</b> Stunden</span>
    <span class="pill">🔗 Pearson r = <b>${r.toLocaleString('de-DE',{maximumFractionDigits:3})}</b></span>
    <span class="pill">📈 ${cmpModB} ≈ <b>${slope.toLocaleString('de-DE',{maximumFractionDigits:3})}</b> · ${cmpModA} + <b>${intercept.toLocaleString('de-DE',{maximumFractionDigits:2})}</b></span>
    <span class="pill">Δ Ø: <b>${fmt(meanDelta, unit)}</b></span>
    <span class="pill">Δ Min: <b>${fmt(minDelta, unit)}</b></span>
    <span class="pill">Δ Max: <b>${fmt(maxDelta, unit)}</b></span>`;
  container.appendChild(info);

  // ----- Card 1: Scatter A vs B with regression line -----
  const card1 = document.createElement('div');
  card1.className = 'chart-card';
  card1.innerHTML = `
    <div class="chart-header"><h2>Korrelation: ${cmpModA} vs ${cmpModB}</h2>
      <span class="unit-badge">${unit}</span></div>
    <div class="chart-wrap tall"><canvas id="cmpScatter"></canvas></div>`;
  container.appendChild(card1);

  const xMin = Math.min(...paired.map(p => p.a));
  const xMax = Math.max(...paired.map(p => p.a));
  cmpCharts.scatter = new Chart(document.getElementById('cmpScatter').getContext('2d'), {
    type: 'scatter',
    data: {
      datasets: [
        { label: 'Stundenmittel', data: paired.map(p => ({x: p.a, y: p.b})),
          backgroundColor: colA + '55', borderColor: 'transparent', pointRadius: 2 },
        { label: 'Regression', type: 'line',
          data: [{x: xMin, y: slope*xMin + intercept}, {x: xMax, y: slope*xMax + intercept}],
          borderColor: colB, backgroundColor: 'transparent', borderWidth: 2,
          pointRadius: 0, showLine: true },
        { label: 'Identität (1:1)', type: 'line',
          data: [{x: xMin, y: xMin}, {x: xMax, y: xMax}],
          borderColor: '#8b949e', backgroundColor: 'transparent', borderWidth: 1,
          borderDash:[4,4], pointRadius: 0, showLine: true },
      ],
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      scales: {
        x: { type: 'linear', title: { display: true, text: cmpModA + ' [' + unit + ']', color: '#8b949e' },
             grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
        y: { type: 'linear', title: { display: true, text: cmpModB + ' [' + unit + ']', color: '#8b949e' },
             grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
      },
      plugins: {
        legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10 } },
        tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                   titleColor: '#e6edf3', bodyColor: '#8b949e',
                   callbacks: {
                     label: ctx => ` ${cmpModA}: ${ctx.parsed.x?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}, ${cmpModB}: ${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}`
                   } },
      },
    },
  });

  // ----- Card 2: Delta-Verlauf (A - B) über Zeit (tägl.) -----
  const card2 = document.createElement('div');
  card2.className = 'chart-card';
  card2.innerHTML = `
    <div class="chart-header"><h2>Differenz im Zeitverlauf: ${cmpModA} − ${cmpModB} (Tagesmittel)</h2>
      <span class="unit-badge">${unit}</span></div>
    <div class="chart-wrap tall"><canvas id="cmpDelta"></canvas></div>`;
  container.appendChild(card2);

  // Build daily-aligned deltas
  const aDay = aggregateData(sData.filter(d => d.module === cmpModA), 'daily');
  const bDay = aggregateData(sData.filter(d => d.module === cmpModB), 'daily');
  const bDayMap = new Map(bDay.map(d => [d.ts, d.value]));
  const dailyDeltas = aDay.filter(d => bDayMap.has(d.ts))
                          .map(d => ({ x: d.ts, y: Math.round((d.value - bDayMap.get(d.ts))*100)/100 }));

  cmpCharts.delta = new Chart(document.getElementById('cmpDelta').getContext('2d'), {
    type: 'line',
    data: {
      datasets: [
        { label: `${cmpModA} − ${cmpModB}`, data: dailyDeltas,
          borderColor: colA, backgroundColor: colA + '33',
          borderWidth: 1.5, pointRadius: 0, tension: 0.3,
          fill: { target: 'origin', above: colA + '22', below: colB + '22' } },
      ],
    },
    options: commonChartOpts(unit, true),
  });

  // ----- Card 3: Monthly side-by-side bars per module -----
  const card3 = document.createElement('div');
  card3.className = 'chart-card';
  card3.innerHTML = `
    <div class="chart-header"><h2>Monatsmittel je Modul</h2>
      <span class="unit-badge">${unit}</span></div>
    <div class="chart-wrap tall"><canvas id="cmpMonthly"></canvas></div>`;
  container.appendChild(card3);

  const aMon = aggregateData(sData.filter(d => d.module === cmpModA), 'monthly');
  const bMon = aggregateData(sData.filter(d => d.module === cmpModB), 'monthly');
  const allMonths = [...new Set([...aMon.map(d => d.ts), ...bMon.map(d => d.ts)])].sort();
  const aByT = new Map(aMon.map(d => [d.ts, d.value]));
  const bByT = new Map(bMon.map(d => [d.ts, d.value]));

  cmpCharts.monthly = new Chart(document.getElementById('cmpMonthly').getContext('2d'), {
    type: 'bar',
    data: {
      labels: allMonths.map(t => fmtMonth(t)),
      datasets: [
        { label: cmpModA, data: allMonths.map(t => aByT.get(t) ?? null),
          backgroundColor: colA + 'cc', borderColor: colA, borderWidth: 1 },
        { label: cmpModB, data: allMonths.map(t => bByT.get(t) ?? null),
          backgroundColor: colB + 'cc', borderColor: colB, borderWidth: 1 },
      ],
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      scales: {
        x: { grid: { color:'#30363d' }, ticks: { color:'#8b949e', maxTicksLimit: 12 } },
        y: { grid: { color:'#30363d' }, ticks: { color:'#8b949e',
             callback: v => v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') } },
      },
      plugins: {
        legend: { labels: { color:'#e6edf3', boxWidth: 12, padding: 10 } },
        tooltip: { backgroundColor: '#161b22', borderColor:'#30363d', borderWidth: 1,
                   titleColor: '#e6edf3', bodyColor: '#8b949e',
                   callbacks: { label: ctx => ` ${ctx.dataset.label}: ${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}` } },
      },
    },
  });
}
function heatColor(t) {
  const stops = [
    [0.00, [30, 58,138]], [0.25, [88,166,255]], [0.50, [240,228, 66]],
    [0.75, [245,158, 11]], [1.00, [220, 38, 38]],
  ];
  for (let i=0; i<stops.length-1; i++) {
    if (t <= stops[i+1][0]) {
      const a = stops[i], b = stops[i+1];
      const f = (t - a[0]) / (b[0] - a[0]);
      const c = a[1].map((v,j) => Math.round(v + (b[1][j]-v) * f));
      return `rgb(${c[0]},${c[1]},${c[2]})`;
    }
  }
  return 'rgb(220,38,38)';
}

function fmtDT(ts)    { return new Date(ts).toLocaleString('de-DE', {day:'2-digit',month:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit'}); }
function fmtDay(ts)   { return new Date(ts).toLocaleDateString('de-DE', {weekday:'short',day:'2-digit',month:'2-digit',year:'numeric'}); }
function fmtMonth(ts) { return new Date(ts).toLocaleDateString('de-DE', {month:'long', year:'numeric'}); }

function commonChartOpts(unit, withZoom) {
  const opts = {
    responsive: true, maintainAspectRatio: false,
    animation: { duration: 300 },
    interaction: { mode: 'index', intersect: false },
    scales: {
      x: { type: 'time',
           time: { tooltipFormat: 'dd.MM.yyyy HH:mm', displayFormats: { hour:'dd.MM HH:mm', day:'dd.MM.yy', week:'dd.MM.yy', month:'MMM yy', year:'yyyy' } },
           grid: { color: '#30363d' }, ticks: { color: '#8b949e', maxTicksLimit: 8 } },
      y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e',
           callback: v => v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') } },
    },
    plugins: {
      legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 12 } },
      tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                 titleColor: '#e6edf3', bodyColor: '#8b949e',
                 callbacks: { label: ctx => ` ${ctx.dataset.label}: ${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}` } },
    },
  };
  if (withZoom) {
    opts.plugins.zoom = {
      zoom: { wheel: { enabled: true }, pinch: { enabled: true }, mode: 'x' },
      pan:  { enabled: true, mode: 'x' },
    };
  }
  return opts;
}

/* ── Climate change: warming trend, anomalies, stripes, decades, threshold days ── */
let climateCharts = {};
let climateSensor = null, climateModule = null;
let climateRefStart = null, climateRefEnd = null;
let climateMinMaxYears = null;  // Set<number> of years for daily min/max overlay (null = last 3)
let climateTropThreshold = 20;  // °C, slider value for tropical-nights chart (Tmin > threshold)
let climateHotThreshold  = 30;  // °C, slider value for hot-days chart (Tmax > threshold)

/* ── Extreme state ── */
let extremeCharts = {};
let extremeSensor = null, extremeModule = null;
let extremeHeatThr = 25;
let extremeColdThr = 0;

function renderClimate(raw) {
  const container = document.getElementById('climateContainer');
  Object.values(climateCharts).forEach(c => c.destroy());
  climateCharts = {};
  container.innerHTML = '';

  // Prefer temperature sensors (°C unit)
  const allSensors = [...new Set(raw.map(d => d.sensor))];
  const tempSensors = allSensors.filter(s => {
    const u = PAYLOAD.units[s] || '';
    return /°?\s*C/i.test(u) || /temp/i.test(s);
  });
  const sensors = tempSensors.length ? tempSensors : allSensors;
  if (!sensors.length) { container.innerHTML = '<div class="no-data">Keine Daten.</div>'; return; }
  if (!climateSensor || !sensors.includes(climateSensor)) climateSensor = sensors[0];

  const sData = raw.filter(d => d.sensor === climateSensor);
  const modules = ['(alle gewählten Module)', ...new Set(sData.map(d => d.module))].sort();
  if (!climateModule || !modules.includes(climateModule)) climateModule = modules[0];

  const mData = climateModule === '(alle gewählten Module)' ? sData : sData.filter(d => d.module === climateModule);
  const unit = PAYLOAD.units[climateSensor] || sData[0]?.unit || '';

  // Yearly means / mins / maxes
  const yearly = aggregateMinAvgMax(mData, 'yearly');
  // Collapse over multiple modules when "(alle ...)": average per year
  const yMap = {};
  yearly.forEach(r => {
    const y = new Date(r.ts).getFullYear();
    if (!yMap[y]) yMap[y] = { y, avgs:[], mins:[], maxs:[], ns:0 };
    yMap[y].avgs.push(r.avg); yMap[y].mins.push(r.min); yMap[y].maxs.push(r.max); yMap[y].ns += r.n;
  });
  const yearsArr = Object.values(yMap).map(y => ({
    year: y.y,
    avg: y.avgs.reduce((a,b)=>a+b,0)/y.avgs.length,
    min: Math.min(...y.mins),
    max: Math.max(...y.maxs),
    n:   y.ns,
  })).sort((a,b) => a.year - b.year);

  const coverageByYear = {};
  mData.forEach(d => {
    const dt = new Date(d.ts);
    const yr = dt.getFullYear();
    if (!coverageByYear[yr]) coverageByYear[yr] = { months: new Set(), days: new Set() };
    coverageByYear[yr].months.add(dt.getMonth());
    coverageByYear[yr].days.add(`${yr}-${dt.getMonth()}-${dt.getDate()}`);
  });
  const daysInYear = (yr) => new Date(yr, 1, 29).getMonth() === 1 ? 366 : 365;
  const maxCoveredDays = Math.max(0, ...Object.values(coverageByYear).map(c => c.days.size));
  const currentCalendarYear = new Date().getFullYear();
  const recordEligibleYears = new Set(yearsArr
    .filter(y => {
      const cov = coverageByYear[y.year];
      if (!cov || y.year >= currentCalendarYear || cov.months.size !== 12) return false;
      const minCoveredDays = Math.min(
        Math.floor(daysInYear(y.year) * 0.9),
        Math.floor(maxCoveredDays * 0.9)
      );
      return cov.days.size >= minCoveredDays;
    })
    .map(y => y.year));

  if (yearsArr.length < 2) {
    container.innerHTML = `<div class="no-data">Für Klima-Analysen werden mindestens 2 Jahre Daten benötigt. Aktuell: ${yearsArr.length} Jahr(e). Tipp: links den Zeitraum auf <b>„Alles"</b> stellen.</div>`;
    // still render controls so user can switch sensor
  }

  const minYr = yearsArr[0]?.year, maxYr = yearsArr[yearsArr.length-1]?.year;
  // Default reference: first 10 years (or first half if dataset shorter)
  if (climateRefStart === null || climateRefStart < minYr || climateRefStart > maxYr) {
    climateRefStart = minYr;
  }
  if (climateRefEnd === null || climateRefEnd < minYr || climateRefEnd > maxYr) {
    climateRefEnd = Math.min(maxYr, minYr + Math.max(0, Math.min(9, Math.floor(yearsArr.length/2) - 1)));
    if (climateRefEnd < climateRefStart) climateRefEnd = climateRefStart;
  }

  // ----- Controls -----
  const ctrl = document.createElement('div');
  ctrl.className = 'trend-controls';
  const yearOpts = (sel) => yearsArr.map(y => `<option value="${y.year}" ${y.year===sel?'selected':''}>${y.year}</option>`).join('');
  ctrl.innerHTML = `
    <label>Sensor:</label>
    <select id="climSensorSel">${sensors.map(s => `<option ${s===climateSensor?'selected':''}>${s}</option>`).join('')}</select>
    <label>Modul:</label>
    <select id="climModSel">${modules.map(m => `<option ${m===climateModule?'selected':''}>${m}</option>`).join('')}</select>
    <label>Referenzperiode:</label>
    <select id="climRefStart">${yearOpts(climateRefStart)}</select>
    <span style="color:var(--muted);font-size:12px;">bis</span>
    <select id="climRefEnd">${yearOpts(climateRefEnd)}</select>`;
  container.appendChild(ctrl);
  ctrl.querySelector('#climSensorSel').onchange = e => { climateSensor = e.target.value; climateModule = null; climateRefStart = climateRefEnd = null; renderClimate(raw); };
  ctrl.querySelector('#climModSel').onchange    = e => { climateModule = e.target.value; renderClimate(raw); };
  ctrl.querySelector('#climRefStart').onchange  = e => { climateRefStart = +e.target.value; if (climateRefEnd < climateRefStart) climateRefEnd = climateRefStart; renderClimate(raw); };
  ctrl.querySelector('#climRefEnd').onchange    = e => { climateRefEnd   = +e.target.value; if (climateRefStart > climateRefEnd) climateRefStart = climateRefEnd; renderClimate(raw); };

  if (yearsArr.length < 2) return;

  // Reference mean
  const refYears = yearsArr.filter(y => y.year >= climateRefStart && y.year <= climateRefEnd);
  const refMean = refYears.reduce((a,b) => a + b.avg, 0) / (refYears.length || 1);

  // Linear regression on yearly means (x = year as days since first year)
  const regPts = yearsArr.map(y => ({ ts: new Date(y.year, 6, 1).getTime(), value: y.avg }));
  const reg = linearRegression(regPts);
  const slopePerDecade = reg ? reg.slopePerYear * 10 : 0;
  const totalChange    = reg ? reg.slopePerYear * (maxYr - minYr) : 0;

  // Anomalies
  const anomalies = yearsArr.map(y => ({ year: y.year, anom: y.avg - refMean, avg: y.avg }));
  const anomMin = Math.min(...anomalies.map(a => a.anom));
  const anomMax = Math.max(...anomalies.map(a => a.anom));
  const anomAbs = Math.max(Math.abs(anomMin), Math.abs(anomMax)) || 1;

  // Color helpers
  const stripeColor = (anom) => {
    // -1..0 blue → white, 0..+1 white → red (Ed Hawkins style)
    const t = Math.max(-1, Math.min(1, anom / anomAbs));
    if (t >= 0) {
      // white (255,245,235) → dark red (165,15,21)
      const r = Math.round(255 + (165-255)*t);
      const g = Math.round(245 + ( 15-245)*t);
      const b = Math.round(235 + ( 21-235)*t);
      return `rgb(${r},${g},${b})`;
    } else {
      const k = -t;
      const r = Math.round(255 + ( 33-255)*k);
      const g = Math.round(245 + (102-245)*k);
      const b = Math.round(235 + (172-235)*k);
      return `rgb(${r},${g},${b})`;
    }
  };

  // ----- Stats pills -----
  const info = document.createElement('div');
  info.className = 'trend-info';
  const upDown = slopePerDecade >= 0 ? 'up' : 'down';
  const recordYearsArr = yearsArr.filter(y => recordEligibleYears.has(y.year));
  const warmestRecordYear = recordYearsArr.length ? recordYearsArr.reduce((a,b)=>b.avg>a.avg?b:a) : null;
  const coldestRecordYear = recordYearsArr.length ? recordYearsArr.reduce((a,b)=>b.avg<a.avg?b:a) : null;
  info.innerHTML = `
    <span class="pill">📅 Zeitraum: <b>${minYr} – ${maxYr}</b> (${yearsArr.length} Jahre)</span>
    <span class="pill">📐 Referenz Ø: <b>${fmt(refMean, unit)}</b> <span style="opacity:.6">(${climateRefStart}–${climateRefEnd})</span></span>
    <span class="pill ${upDown}">📈 Trend: <b>${(slopePerDecade>=0?'+':'')}${slopePerDecade.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}/Dekade</b></span>
    <span class="pill ${upDown}">Σ ${minYr}→${maxYr}: <b>${(totalChange>=0?'+':'')}${totalChange.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}</b></span>
    ${warmestRecordYear ? `<span class="pill">🔥 wärmstes: <b>${warmestRecordYear.year}</b> (${fmt(warmestRecordYear.avg, unit)})</span>` : ''}
    ${coldestRecordYear ? `<span class="pill">❄️ kältestes: <b>${coldestRecordYear.year}</b> (${fmt(coldestRecordYear.avg, unit)})</span>` : ''}`;
  container.appendChild(info);

  // ----- Card 1: Warming Stripes (Ed Hawkins style) -----
  const card1 = document.createElement('div');
  card1.className = 'chart-card';
  card1.innerHTML = `
    <div class="chart-header"><h2>🌡️ Erwärmungsstreifen (Warming Stripes)</h2>
      <span class="unit-badge">${unit}</span></div>
    <div class="chart-wrap"><canvas id="climStripes"></canvas></div>
    <div class="chart-hint">Jeder Streifen = 1 Jahr. Blau = kühler, Rot = wärmer als Ø ${climateRefStart}–${climateRefEnd}. Inspiriert von Ed Hawkins (#ShowYourStripes).</div>`;
  container.appendChild(card1);

  climateCharts.stripes = new Chart(document.getElementById('climStripes').getContext('2d'), {
    type: 'bar',
    data: {
      labels: yearsArr.map(y => y.year),
      datasets: [{
        label: 'Anomalie',
        data: yearsArr.map(() => 1),
        backgroundColor: anomalies.map(a => stripeColor(a.anom)),
        borderWidth: 0, barPercentage: 1.0, categoryPercentage: 1.0,
      }],
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      scales: {
        x: { grid: { display: false }, ticks: { color: '#8b949e', maxRotation: 0, autoSkipPadding: 20 } },
        y: { display: false, min: 0, max: 1 },
      },
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
          titleColor: '#e6edf3', bodyColor: '#8b949e',
          callbacks: {
            title: items => `Jahr ${items[0].label}`,
            label: ctx => {
              const a = anomalies[ctx.dataIndex];
              const sign = a.anom >= 0 ? '+' : '';
              return [` Ø ${fmt(a.avg, unit)}`,
                      ` Anomalie: ${sign}${a.anom.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}`];
            },
          },
        },
      },
    },
  });

  // ----- Card 2: Anomalies bar chart with trend line -----
  const card2 = document.createElement('div');
  card2.className = 'chart-card';
  card2.innerHTML = `
    <div class="chart-header"><h2>📊 Jahres-Anomalien (relativ zu ${climateRefStart}–${climateRefEnd})</h2>
      <span class="unit-badge">${unit}</span></div>
    <div class="chart-wrap tall"><canvas id="climAnom"></canvas></div>
    <div class="chart-hint">Balken = Abweichung des Jahresmittels von der Referenzperiode. Linie = lineare Regression (${slopePerDecade>=0?'+':''}${slopePerDecade.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}/Dekade).</div>`;
  container.appendChild(card2);

  // Build regression line over years
  const regLine = yearsArr.map(y => {
    const t = new Date(y.year, 6, 1).getTime();
    return reg ? (reg.intercept + reg.slope * (t - reg.t0) / 86400000) - refMean : 0;
  });

  climateCharts.anom = new Chart(document.getElementById('climAnom').getContext('2d'), {
    type: 'bar',
    data: {
      labels: yearsArr.map(y => y.year),
      datasets: [
        {
          label: 'Anomalie',
          data: anomalies.map(a => Math.round(a.anom*100)/100),
          backgroundColor: anomalies.map(a => a.anom >= 0 ? '#f8514999' : '#58a6ff99'),
          borderColor:     anomalies.map(a => a.anom >= 0 ? '#f85149'   : '#58a6ff'),
          borderWidth: 1, order: 2,
        },
        {
          label: 'Linearer Trend',
          type: 'line', data: regLine,
          borderColor: '#d29922', borderWidth: 2.5, pointRadius: 0,
          tension: 0, fill: false, order: 1,
        },
      ],
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      scales: {
        x: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
        y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e',
             callback: v => (v>=0?'+':'') + v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') },
             title: { display: true, text: `Δ vs. Ø ${climateRefStart}–${climateRefEnd}`, color: '#8b949e' } },
      },
      plugins: {
        legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10 } },
        tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                   titleColor: '#e6edf3', bodyColor: '#8b949e',
                   callbacks: { label: ctx => ` ${ctx.dataset.label}: ${(ctx.parsed.y>=0?'+':'')}${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}` } },
      },
    },
  });

  // ----- Card 3: Yearly mean with moving averages -----
  const card3 = document.createElement('div');
  card3.className = 'chart-card';
  card3.innerHTML = `
    <div class="chart-header"><h2>📈 Jahresmittel mit gleitenden Mittelwerten</h2>
      <span class="unit-badge">${unit}</span></div>
    <div class="chart-wrap tall"><canvas id="climLine"></canvas></div>
    <div class="chart-hint">Rohwerte (dünn) glätten sich durch 5- und 10-Jahres-Mittel (dick), die langfristige Trends sichtbar machen.</div>`;
  container.appendChild(card3);

  const movAvg = (arr, w) => arr.map((_, i) => {
    const s = Math.max(0, i - Math.floor(w/2));
    const e = Math.min(arr.length, i + Math.ceil(w/2));
    const slice = arr.slice(s, e);
    return slice.reduce((a,b)=>a+b,0)/slice.length;
  });
  const yAvgs = yearsArr.map(y => y.avg);
  const ma5  = yearsArr.length >= 5  ? movAvg(yAvgs, 5)  : null;
  const ma10 = yearsArr.length >= 10 ? movAvg(yAvgs, 10) : null;

  // Regression line in absolute units
  const regAbsLine = reg ? yearsArr.map(y => {
    const t = new Date(y.year, 6, 1).getTime();
    return reg.intercept + reg.slope * (t - reg.t0) / 86400000;
  }) : null;

  const lineDatasets = [
    { label: 'Jahresmittel', data: yAvgs, borderColor: '#8b949e',
      backgroundColor: 'transparent', borderWidth: 1.2, pointRadius: 2, tension: 0.2 },
  ];
  if (ma5)  lineDatasets.push({ label: '5-Jahres-Mittel',  data: ma5,
            borderColor: '#3fb950', backgroundColor: 'transparent', borderWidth: 2.5, pointRadius: 0, tension: 0.3 });
  if (ma10) lineDatasets.push({ label: '10-Jahres-Mittel', data: ma10,
            borderColor: '#bc8cff', backgroundColor: 'transparent', borderWidth: 2.5, pointRadius: 0, tension: 0.3 });
  if (regAbsLine) lineDatasets.push({ label: 'Linearer Trend', data: regAbsLine,
            borderColor: '#d29922', backgroundColor: 'transparent', borderWidth: 2, borderDash: [6,4], pointRadius: 0, tension: 0 });

  climateCharts.line = new Chart(document.getElementById('climLine').getContext('2d'), {
    type: 'line',
    data: { labels: yearsArr.map(y => y.year), datasets: lineDatasets },
    options: {
      responsive: true, maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      scales: {
        x: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
        y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e',
             callback: v => v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') } },
      },
      plugins: {
        legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10 } },
        tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                   titleColor: '#e6edf3', bodyColor: '#8b949e',
                   callbacks: { label: ctx => ` ${ctx.dataset.label}: ${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}` } },
      },
    },
  });

  // ----- Card 4: Decade comparison -----
  const card4 = document.createElement('div');
  card4.className = 'chart-card';
  card4.innerHTML = `
    <div class="chart-header"><h2>🗓️ Dekaden-Vergleich</h2>
      <span class="unit-badge">${unit}</span></div>
    <div class="chart-wrap"><canvas id="climDecade"></canvas></div>
    <div class="chart-hint">Mittelwert pro Dekade (10 Jahre). Glättet kurzfristige Schwankungen und zeigt strukturelle Verschiebungen.</div>`;
  container.appendChild(card4);

  const decades = {};
  yearsArr.forEach(y => {
    const d = Math.floor(y.year / 10) * 10;
    if (!decades[d]) decades[d] = { sum:0, n:0, min:Infinity, max:-Infinity };
    decades[d].sum += y.avg; decades[d].n += 1;
    if (y.min < decades[d].min) decades[d].min = y.min;
    if (y.max > decades[d].max) decades[d].max = y.max;
  });
  const decKeys = Object.keys(decades).map(Number).sort();
  const decMeans = decKeys.map(k => decades[k].sum / decades[k].n);
  const decMins  = decKeys.map(k => decades[k].min);
  const decMaxs  = decKeys.map(k => decades[k].max);
  // color decades by warming
  const decMinV = Math.min(...decMeans), decMaxV = Math.max(...decMeans);
  const decColors = decMeans.map(v => {
    const t = (v - decMinV) / (decMaxV - decMinV || 1);
    return stripeColor((v - refMean) / (anomAbs || 1) * anomAbs);
  });

  climateCharts.decade = new Chart(document.getElementById('climDecade').getContext('2d'), {
    type: 'bar',
    data: {
      labels: decKeys.map(k => k + 'er'),
      datasets: [
        { label: 'Min',  data: decMins,  backgroundColor: '#58a6ff66', borderColor:'#58a6ff', borderWidth: 1 },
        { label: 'Ø',    data: decMeans, backgroundColor: decColors,   borderColor:'#e6edf3', borderWidth: 1 },
        { label: 'Max',  data: decMaxs,  backgroundColor: '#f8514966', borderColor:'#f85149', borderWidth: 1 },
      ],
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      scales: {
        x: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
        y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e',
             callback: v => v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') } },
      },
      plugins: {
        legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10 } },
        tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                   titleColor: '#e6edf3', bodyColor: '#8b949e',
                   callbacks: { label: ctx => ` ${ctx.dataset.label}: ${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}` } },
      },
    },
  });

  // ----- Card 5: Threshold days per year (only meaningful for temperature in °C) -----
  if (/°?\s*C/i.test(unit) || /temp/i.test(climateSensor)) {
    const card5 = document.createElement('div');
    card5.className = 'chart-card';
    card5.innerHTML = `
      <div class="chart-header"><h2>🌞 Schwellwert-Tage pro Jahr</h2>
        <span class="unit-badge">Tage</span></div>
      <div class="chart-wrap tall"><canvas id="climThresh"></canvas></div>
      <div class="chart-hint">Heiße Tage (Tmax ≥ 30 °C), Sommertage (≥ 25 °C), Tropennächte (Tmin ≥ 20 °C), Frosttage (Tmin < 0 °C), Eistage (Tmax < 0 °C). Berechnet aus Tagesmin/-max je Jahr.</div>`;
    container.appendChild(card5);

    // Daily aggregation across modules: per day take min/max across all included modules
    const daily = aggregateMinAvgMax(mData, 'daily');
    const dayAgg = {};
    daily.forEach(r => {
      const d = new Date(r.ts);
      const dk = `${d.getFullYear()}-${d.getMonth()}-${d.getDate()}`;
      if (!dayAgg[dk]) dayAgg[dk] = { year: d.getFullYear(), min: r.min, max: r.max };
      else {
        if (r.min < dayAgg[dk].min) dayAgg[dk].min = r.min;
        if (r.max > dayAgg[dk].max) dayAgg[dk].max = r.max;
      }
    });
    const byYr = {};
    Object.values(dayAgg).forEach(d => {
      if (!byYr[d.year]) byYr[d.year] = { hot:0, summer:0, tropical:0, frost:0, ice:0 };
      if (d.max >= 30) byYr[d.year].hot++;
      if (d.max >= 25) byYr[d.year].summer++;
      if (d.min >= 20) byYr[d.year].tropical++;
      if (d.min <  0)  byYr[d.year].frost++;
      if (d.max <  0)  byYr[d.year].ice++;
    });
    const thrYears = Object.keys(byYr).map(Number).sort();
    const mkDs = (key, color, label) => ({
      label, data: thrYears.map(y => byYr[y][key]),
      borderColor: color, backgroundColor: color + '22',
      borderWidth: 2, pointRadius: 2, tension: 0.3, fill: false,
    });

    climateCharts.thresh = new Chart(document.getElementById('climThresh').getContext('2d'), {
      type: 'line',
      data: {
        labels: thrYears,
        datasets: [
          mkDs('hot',      '#f85149', 'Heiße Tage (≥30 °C)'),
          mkDs('summer',   '#d29922', 'Sommertage (≥25 °C)'),
          mkDs('tropical', '#bc8cff', 'Tropennächte (Tmin≥20 °C)'),
          mkDs('frost',    '#58a6ff', 'Frosttage (Tmin<0 °C)'),
          mkDs('ice',      '#39c5cf', 'Eistage (Tmax<0 °C)'),
        ],
      },
      options: {
        responsive: true, maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        scales: {
          x: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
          y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' }, beginAtZero: true,
               title: { display: true, text: 'Tage / Jahr', color: '#8b949e' } },
        },
        plugins: {
          legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10 } },
          tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                     titleColor: '#e6edf3', bodyColor: '#8b949e' },
        },
      },
    });
  }

  // ----- Card 6: Monthly trend grid (warming per calendar month) -----
  if (yearsArr.length >= 3) {
    const card6 = document.createElement('div');
    card6.className = 'chart-card';
    card6.innerHTML = `
      <div class="chart-header"><h2>📆 Erwärmung nach Kalendermonat</h2>
        <span class="unit-badge">${unit}/Dekade</span></div>
      <div class="chart-wrap"><canvas id="climMonthTrend"></canvas></div>
      <div class="chart-hint">Linearer Trend (°C pro Dekade) separat für jeden Kalendermonat – zeigt, ob z.B. Winter oder Sommer stärker aufheizen.</div>`;
    container.appendChild(card6);

    // Monthly mean per (year, month)
    const monthly = aggregateData(mData, 'monthly');
    const byYM = {};
    monthly.forEach(r => {
      const dt = new Date(r.ts);
      const y = dt.getFullYear(), m = dt.getMonth();
      const k = `${y}-${m}`;
      if (!byYM[k]) byYM[k] = { y, m, vals: [] };
      byYM[k].vals.push(r.value);
    });
    const monthSlopes = [];
    for (let m = 0; m < 12; m++) {
      const pts = Object.values(byYM)
        .filter(o => o.m === m)
        .map(o => ({ ts: new Date(o.y, m, 1).getTime(), value: o.vals.reduce((a,b)=>a+b,0)/o.vals.length }))
        .sort((a,b) => a.ts - b.ts);
      const r = linearRegression(pts);
      monthSlopes.push(r ? r.slopePerYear * 10 : 0);
    }
    const monthNames = ['Jan','Feb','Mär','Apr','Mai','Jun','Jul','Aug','Sep','Okt','Nov','Dez'];
    const msAbs = Math.max(...monthSlopes.map(Math.abs)) || 1;
    const monthColors = monthSlopes.map(s => {
      const t = s / msAbs;
      return t >= 0 ? `rgba(248,81,73,${0.4 + 0.6*t})` : `rgba(88,166,255,${0.4 + 0.6*(-t)})`;
    });

    climateCharts.monthTrend = new Chart(document.getElementById('climMonthTrend').getContext('2d'), {
      type: 'bar',
      data: {
        labels: monthNames,
        datasets: [{
          label: 'Trend',
          data: monthSlopes.map(s => Math.round(s*100)/100),
          backgroundColor: monthColors,
          borderColor: monthColors.map(c => c.replace(/[\d.]+\)$/, '1)')),
          borderWidth: 1,
        }],
      },
      options: {
        responsive: true, maintainAspectRatio: false,
        scales: {
          x: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
          y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e',
               callback: v => (v>=0?'+':'') + v.toLocaleString('de-DE',{maximumFractionDigits:2}) + ' ' + unit + '/Dek.' } },
        },
        plugins: {
          legend: { display: false },
          tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                     titleColor: '#e6edf3', bodyColor: '#8b949e',
                     callbacks: { label: ctx => ` ${(ctx.parsed.y>=0?'+':'')}${ctx.parsed.y.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}/Dekade` } },
        },
      },
    });
  }

  // ----- Card 7: Daily Min/Max envelopes per selected year (DOY x-axis) -----
  {
    // Daily min/max per (year, day-of-year using synthetic 2000 base)
    const daily = aggregateMinAvgMax(mData, 'daily');
    const dayBy = {};  // {year: {synthTs: {min, max}}}
    daily.forEach(r => {
      const d = new Date(r.ts);
      const y = d.getFullYear();
      const synth = new Date(2000, d.getMonth(), d.getDate()).getTime();
      if (!dayBy[y]) dayBy[y] = {};
      const e = dayBy[y][synth];
      if (!e) dayBy[y][synth] = { min: r.min, max: r.max };
      else {
        if (r.min < e.min) e.min = r.min;
        if (r.max > e.max) e.max = r.max;
      }
    });
    const mmYears = Object.keys(dayBy).map(Number).sort();

    // Initialise / sync year selection
    if (!climateMinMaxYears) {
      climateMinMaxYears = new Set(mmYears.slice(-3));  // default: last 3 years
    } else {
      [...climateMinMaxYears].forEach(y => { if (!mmYears.includes(y)) climateMinMaxYears.delete(y); });
      if (!climateMinMaxYears.size && mmYears.length) climateMinMaxYears.add(mmYears[mmYears.length-1]);
    }

    const palette = ['#58a6ff','#3fb950','#d29922','#f85149','#bc8cff','#ff7b72','#39c5cf','#ffa657','#7ee787','#f0883e'];
    const mmYearColor = {};
    mmYears.forEach((y, i) => { mmYearColor[y] = palette[i % palette.length]; });

    const card7 = document.createElement('div');
    card7.className = 'chart-card';
    card7.innerHTML = `
      <div class="chart-header"><h2>🌡️ Tagesextrema im Jahresverlauf (Min/Max pro Tag)</h2>
        <span class="unit-badge">${unit}</span></div>
      <div id="climMinMaxYearChips" class="year-chips"></div>
      <div class="chart-wrap tall"><canvas id="climMinMax"></canvas></div>
      <div class="chart-hint">Pro Jahr ein farbiges Band zwischen Tagesminimum und Tagesmaximum. X-Achse: Tag im Jahr. Jahre per Klick überlagern und vergleichen.</div>`;
    container.appendChild(card7);

    const chipsEl = document.getElementById('climMinMaxYearChips');
    const renderChips = () => {
      chipsEl.innerHTML =
        `<span class="label">Jahre:</span>` +
        mmYears.map(y => {
          const active = climateMinMaxYears.has(y);
          return `<button class="year-chip${active?' active':''}" data-year="${y}">`
               + `<span class="swatch" style="background:${mmYearColor[y]}"></span>${y}</button>`;
        }).join('') +
        `<button class="link-btn" data-act="all">Alle</button>` +
        `<button class="link-btn" data-act="last2">Letzte 2</button>` +
        `<button class="link-btn" data-act="last3">Letzte 3</button>` +
        `<button class="link-btn" data-act="last5">Letzte 5</button>` +
        `<button class="link-btn" data-act="oldnew">Ältestes + Neuestes</button>`;
    };
    renderChips();
    chipsEl.addEventListener('click', e => {
      const chip = e.target.closest('.year-chip');
      const link = e.target.closest('.link-btn');
      if (chip) {
        const y = +chip.dataset.year;
        if (climateMinMaxYears.has(y)) climateMinMaxYears.delete(y); else climateMinMaxYears.add(y);
        if (!climateMinMaxYears.size) climateMinMaxYears.add(y);
      } else if (link) {
        const act = link.dataset.act;
        if (act === 'all')    climateMinMaxYears = new Set(mmYears);
        if (act === 'last2')  climateMinMaxYears = new Set(mmYears.slice(-2));
        if (act === 'last3')  climateMinMaxYears = new Set(mmYears.slice(-3));
        if (act === 'last5')  climateMinMaxYears = new Set(mmYears.slice(-5));
        if (act === 'oldnew') climateMinMaxYears = new Set([mmYears[0], mmYears[mmYears.length-1]]);
      } else return;
      renderChips();
      rebuildMinMaxChart();
    });

    const hexToRgba = (hex, a) => {
      const h = hex.replace('#','');
      const r = parseInt(h.substring(0,2),16), g = parseInt(h.substring(2,4),16), b = parseInt(h.substring(4,6),16);
      return `rgba(${r},${g},${b},${a})`;
    };

    const buildMinMaxDatasets = () => {
      const ds = [];
      mmYears.filter(y => climateMinMaxYears.has(y)).forEach(y => {
        const color = mmYearColor[y];
        const days = Object.entries(dayBy[y])
          .map(([x, v]) => ({ x: +x, min: v.min, max: v.max }))
          .sort((a,b) => a.x - b.x);
        // Min line first (no fill), then Max with fill back to previous dataset (Min)
        ds.push({
          label: `${y} Min`,
          data: days.map(d => ({ x: d.x, y: d.min })),
          borderColor: color, backgroundColor: 'transparent',
          borderWidth: 1.2, pointRadius: 0, tension: 0.25,
          fill: false, _year: y, _kind: 'min',
        });
        ds.push({
          label: `${y} Max`,
          data: days.map(d => ({ x: d.x, y: d.max })),
          borderColor: color, backgroundColor: hexToRgba(color, 0.18),
          borderWidth: 1.2, pointRadius: 0, tension: 0.25,
          fill: '-1', _year: y, _kind: 'max',
        });
      });
      return ds;
    };

    const rebuildMinMaxChart = () => {
      if (climateCharts.minmax) {
        climateCharts.minmax.data.datasets = buildMinMaxDatasets();
        climateCharts.minmax.update();
      }
    };

    climateCharts.minmax = new Chart(document.getElementById('climMinMax').getContext('2d'), {
      type: 'line',
      data: { datasets: buildMinMaxDatasets() },
      options: {
        responsive: true, maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        scales: {
          x: { type: 'time',
               time: { tooltipFormat: 'dd.MM', displayFormats: { day:'dd.MM', month:'MMM' }, unit: 'month' },
               grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
          y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e',
               callback: v => v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') } },
        },
        plugins: {
          legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10,
            filter: it => it.text.endsWith(' Max'),
            generateLabels: (ch) => {
              const seen = new Set();
              return ch.data.datasets.flatMap((d, i) => {
                if (d._kind !== 'max' || seen.has(d._year)) return [];
                seen.add(d._year);
                return [{ text: String(d._year), fillStyle: d.borderColor, strokeStyle: d.borderColor,
                          lineWidth: 1, hidden: false, datasetIndex: i }];
              });
            },
          } },
          tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                     titleColor: '#e6edf3', bodyColor: '#8b949e',
                     callbacks: { label: ctx => ` ${ctx.dataset.label}: ${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}` } },
          zoom: {
            zoom: { wheel: { enabled: true }, pinch: { enabled: true }, mode: 'x' },
            pan:  { enabled: true, mode: 'x' },
          },
        },
      },
    });
  }

  // ----- Card 8: Jahres-Spanne (Min/Max/Ø) mit Gefrierpunkt-Linie -----
  {
    const card8 = document.createElement('div');
    card8.className = 'chart-card';
    const isTempUnit = /°?\s*C/i.test(unit) || /temp/i.test(climateSensor);
    card8.innerHTML = `
      <div class="chart-header"><h2>📏 Jahres-Spanne: Min / Max / Ø${isTempUnit ? ' (mit Gefrierpunkt)' : ''}</h2>
        <span class="unit-badge">${unit}</span></div>
      <div class="chart-wrap tall"><canvas id="climSpan"></canvas></div>
      <div class="chart-hint">Pro Jahr: Min und Max als Linien (Band dazwischen = Spanne), Jahresmittel als kräftige Linie.${isTempUnit ? ' Gestrichelte Linie bei 0 °C markiert den Gefrierpunkt.' : ''}</div>`;
    container.appendChild(card8);

    const labels = yearsArr.map(y => y.year);
    const datasetsSpan = [
      { label: 'Min',  data: yearsArr.map(y => Math.round(y.min*100)/100),
        borderColor: '#58a6ff', backgroundColor: 'transparent',
        borderWidth: 1.5, pointRadius: 2, tension: 0.25, fill: false, order: 2 },
      { label: 'Max',  data: yearsArr.map(y => Math.round(y.max*100)/100),
        borderColor: '#f85149', backgroundColor: 'rgba(248,81,73,0.12)',
        borderWidth: 1.5, pointRadius: 2, tension: 0.25, fill: '-1', order: 2 },
      { label: 'Ø',    data: yearsArr.map(y => Math.round(y.avg*100)/100),
        borderColor: '#d29922', backgroundColor: 'transparent',
        borderWidth: 2.5, pointRadius: 3, tension: 0.25, fill: false, order: 1 },
    ];
    if (isTempUnit) {
      datasetsSpan.push({
        label: 'Gefrierpunkt (0 °C)',
        data: yearsArr.map(() => 0),
        borderColor: '#39c5cf', backgroundColor: 'transparent',
        borderWidth: 1.5, pointRadius: 0, borderDash: [6, 4], tension: 0, fill: false, order: 0,
      });
    }

    // Spanne-Pills (Min/Max/Ø/Range)
    const spanPills = document.createElement('div');
    spanPills.className = 'trend-info';
    const yMinAll = Math.min(...yearsArr.map(y => y.min));
    const yMaxAll = Math.max(...yearsArr.map(y => y.max));
    const rangeAll = yMaxAll - yMinAll;
    const minRangeYr = yearsArr.reduce((a,b) => (b.max-b.min) < (a.max-a.min) ? b : a);
    const maxRangeYr = yearsArr.reduce((a,b) => (b.max-b.min) > (a.max-a.min) ? b : a);
    spanPills.innerHTML = `
      <span class="pill">❄️ Absolut-Min: <b>${fmt(yMinAll, unit)}</b></span>
      <span class="pill">🔥 Absolut-Max: <b>${fmt(yMaxAll, unit)}</b></span>
      <span class="pill">📏 Gesamt-Spanne: <b>${fmt(rangeAll, unit)}</b></span>
      <span class="pill">🪶 kleinste Jahres-Spanne: <b>${minRangeYr.year}</b> (${fmt(minRangeYr.max - minRangeYr.min, unit)})</span>
      <span class="pill">⚡ größte Jahres-Spanne: <b>${maxRangeYr.year}</b> (${fmt(maxRangeYr.max - maxRangeYr.min, unit)})</span>`;
    card8.insertBefore(spanPills, card8.querySelector('.chart-wrap'));

    climateCharts.span = new Chart(document.getElementById('climSpan').getContext('2d'), {
      type: 'line',
      data: { labels, datasets: datasetsSpan },
      options: {
        responsive: true, maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        scales: {
          x: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
          y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e',
               callback: v => v.toLocaleString('de-DE',{maximumFractionDigits:1}) + (unit?' '+unit:'') } },
        },
        plugins: {
          legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10 } },
          tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                     titleColor: '#e6edf3', bodyColor: '#8b949e',
                     callbacks: { label: ctx => ` ${ctx.dataset.label}: ${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}` } },
        },
      },
    });
  }

  // ----- Card 9: Anzahl Tage je Temperatur-Schwelle pro Jahr -----
  if (/°?\s*C/i.test(unit) || /temp/i.test(climateSensor)) {
    const card9 = document.createElement('div');
    card9.className = 'chart-card';
    card9.innerHTML = `
      <div class="chart-header"><h2>🌡️ Tage pro Jahr unter / über Schwellwerten</h2>
        <span class="unit-badge">Tage</span></div>
      <div class="chart-wrap tall"><canvas id="climThr2"></canvas></div>
      <div class="chart-hint">Kalte Schwellen werden auf <b>Tagesminimum</b> angewendet, warme auf <b>Tagesmaximum</b>. Klick in die Legende blendet einzelne Schwellen aus.</div>`;
    container.appendChild(card9);

    // Daily min/max collapsed across modules in mData
    const daily9 = aggregateMinAvgMax(mData, 'daily');
    const dayAgg9 = {};
    daily9.forEach(r => {
      const d = new Date(r.ts);
      const dk = `${d.getFullYear()}-${d.getMonth()}-${d.getDate()}`;
      if (!dayAgg9[dk]) dayAgg9[dk] = { year: d.getFullYear(), min: r.min, max: r.max };
      else {
        if (r.min < dayAgg9[dk].min) dayAgg9[dk].min = r.min;
        if (r.max > dayAgg9[dk].max) dayAgg9[dk].max = r.max;
      }
    });

    const coldThresh = [-5, 0, 5, 10];  // Tmin < t
    const warmThresh = [20, 25, 30, 35]; // Tmax >= t
    const counts = {};  // {year: {[label]: count}}
    Object.values(dayAgg9).forEach(d => {
      if (!counts[d.year]) counts[d.year] = {};
      coldThresh.forEach(t => {
        const k = `< ${t} °C`;
        counts[d.year][k] = (counts[d.year][k] || 0) + (d.min < t ? 1 : 0);
      });
      warmThresh.forEach(t => {
        const k = `≥ ${t} °C`;
        counts[d.year][k] = (counts[d.year][k] || 0) + (d.max >= t ? 1 : 0);
      });
    });
    const thrYears9 = Object.keys(counts).map(Number).sort();

    // Color gradients: cold = blue→cyan, warm = orange→deep red
    const coldColors = ['#1e3a8a', '#1f6feb', '#58a6ff', '#79c0ff'];
    const warmColors = ['#fbbf24', '#f59e0b', '#f85149', '#7f1d1d'];

    const mkDs9 = (label, color, key) => ({
      label, data: thrYears9.map(y => counts[y][label] || 0),
      borderColor: color, backgroundColor: color + '22',
      borderWidth: 2, pointRadius: 2, tension: 0.3, fill: false,
    });

    const datasets9 = [
      ...coldThresh.map((t, i) => mkDs9(`< ${t} °C`, coldColors[i])),
      ...warmThresh.map((t, i) => mkDs9(`≥ ${t} °C`, warmColors[i])),
    ];

    climateCharts.thr2 = new Chart(document.getElementById('climThr2').getContext('2d'), {
      type: 'line',
      data: { labels: thrYears9, datasets: datasets9 },
      options: {
        responsive: true, maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        scales: {
          x: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
          y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' }, beginAtZero: true,
               title: { display: true, text: 'Tage / Jahr', color: '#8b949e' } },
        },
        plugins: {
          legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 8, font: { size: 11 } } },
          tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                     titleColor: '#e6edf3', bodyColor: '#8b949e' },
        },
      },
    });
  }

  // ----- Card 10: Saison-Anomalien Heatmap (sofort-erkenne wo Extreme lagen) -----
  {
    // Build seasonal means per year. Meteorological seasons:
    //   Winter (Y) = Dec(Y-1) + Jan(Y) + Feb(Y)
    //   Spring (Y) = Mar, Apr, May  (Y)
    //   Summer (Y) = Jun, Jul, Aug  (Y)
    //   Autumn (Y) = Sep, Oct, Nov  (Y)
    const monthly = aggregateData(mData, 'monthly');
    const monthMean = {};  // { 'Y-M': value }
    monthly.forEach(r => {
      const d = new Date(r.ts);
      const k = `${d.getFullYear()}-${d.getMonth()}`;
      // Average across modules within the same year-month
      if (!monthMean[k]) monthMean[k] = { sum: 0, n: 0 };
      monthMean[k].sum += r.value; monthMean[k].n += 1;
    });
    Object.keys(monthMean).forEach(k => { monthMean[k] = monthMean[k].sum / monthMean[k].n; });

    const seasonMonths = {
      Winter:    [[-1, 11], [0, 0], [0, 1]],   // [yearOffset, monthIndex]
      Frühling:  [[0, 2], [0, 3], [0, 4]],
      Sommer:    [[0, 5], [0, 6], [0, 7]],
      Herbst:    [[0, 8], [0, 9], [0, 10]],
    };
    const seasonOrder = ['Winter', 'Frühling', 'Sommer', 'Herbst', 'Jahr'];

    // Compute season means per year (null if any month missing)
    const seasonByYear = {};  // { year: { Winter: x|null, ... } }
    const allYears = yearsArr.map(y => y.year);
    allYears.forEach(yr => {
      seasonByYear[yr] = {};
      Object.entries(seasonMonths).forEach(([s, defs]) => {
        const vals = defs.map(([yo, m]) => monthMean[`${yr + yo}-${m}`]).filter(v => v !== undefined);
        seasonByYear[yr][s] = vals.length === 3 ? vals.reduce((a,b)=>a+b,0)/3 : null;
      });
      // Annual mean from yearsArr
      const yObj = yearsArr.find(o => o.year === yr);
      seasonByYear[yr]['Jahr'] = yObj ? yObj.avg : null;
    });

    // Reference season means over reference period
    const refSeasonMean = {};
    seasonOrder.forEach(s => {
      const vs = [];
      for (let yr = climateRefStart; yr <= climateRefEnd; yr++) {
        const v = seasonByYear[yr] && seasonByYear[yr][s];
        if (v !== null && v !== undefined) vs.push(v);
      }
      refSeasonMean[s] = vs.length ? vs.reduce((a,b)=>a+b,0)/vs.length : null;
    });

    // Anomalies per (year, season)
    const anomGrid = {};  // { year: { season: anom|null } }
    let anomAbsAll = 0;
    allYears.forEach(yr => {
      anomGrid[yr] = {};
      seasonOrder.forEach(s => {
        const v = seasonByYear[yr][s];
        const ref = refSeasonMean[s];
        if (v === null || v === undefined || ref === null) { anomGrid[yr][s] = null; return; }
        const a = v - ref;
        anomGrid[yr][s] = a;
        if (Math.abs(a) > anomAbsAll) anomAbsAll = Math.abs(a);
      });
    });
    if (anomAbsAll === 0) anomAbsAll = 1;

    // Find warmest / coldest year by annual anomaly
    const annualAnoms = allYears
      .filter(yr => recordEligibleYears.has(yr) && anomGrid[yr]['Jahr'] !== null)
      .map(yr => ({ yr, a: anomGrid[yr]['Jahr'] }));
    let warmestYear = null, coldestYear = null;
    if (annualAnoms.length) {
      warmestYear = annualAnoms.reduce((a,b) => b.a > a.a ? b : a).yr;
      coldestYear = annualAnoms.reduce((a,b) => b.a < a.a ? b : a).yr;
    }

    // Find hottest / coldest cell per season across all years
    const seasonExtremes = {};  // { season: {hotYr, hotA, coldYr, coldA} }
    seasonOrder.forEach(s => {
      let hotYr = null, hotA = -Infinity, coldYr = null, coldA = Infinity;
      allYears.forEach(yr => {
        if (!recordEligibleYears.has(yr)) return;
        const a = anomGrid[yr][s];
        if (a === null) return;
        if (a > hotA) { hotA = a; hotYr = yr; }
        if (a < coldA) { coldA = a; coldYr = yr; }
      });
      seasonExtremes[s] = { hotYr, hotA, coldYr, coldA };
    });

    // Diverging color (blue ↔ white ↔ red)
    const divColor = (anom) => {
      const t = Math.max(-1, Math.min(1, anom / anomAbsAll));
      if (t >= 0) {
        const r = Math.round(248 + (185-248)*t);
        const g = Math.round(246 + ( 28-246)*t);
        const b = Math.round(252 + ( 28-252)*t);
        return `rgb(${r},${g},${b})`;
      } else {
        const k = -t;
        const r = Math.round(248 + ( 30-248)*k);
        const g = Math.round(246 + ( 58-246)*k);
        const b = Math.round(252 + (138-252)*k);
        return `rgb(${r},${g},${b})`;
      }
    };

    // Build top banner with key findings
    const findExtremes = () => {
      // Find the single most extreme (hot) seasonal cell across all years
      let topHot = null, topCold = null;
      seasonOrder.filter(s => s !== 'Jahr').forEach(s => {
        const ex = seasonExtremes[s];
        if (ex.hotYr !== null && (topHot === null || ex.hotA > topHot.a)) topHot = { s, yr: ex.hotYr, a: ex.hotA };
        if (ex.coldYr !== null && (topCold === null || ex.coldA < topCold.a)) topCold = { s, yr: ex.coldYr, a: ex.coldA };
      });
      return { topHot, topCold };
    };
    const { topHot, topCold } = findExtremes();

    const banner = document.createElement('div');
    banner.className = 'trend-info';
    const bannerParts = [];
    if (warmestYear !== null) {
      bannerParts.push(`<span class="pill">🔥 Wärmstes Jahr: <b>${warmestYear}</b> (+${anomGrid[warmestYear]['Jahr'].toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit})</span>`);
    }
    if (coldestYear !== null) {
      bannerParts.push(`<span class="pill">🥶 Kältestes Jahr: <b>${coldestYear}</b> (${anomGrid[coldestYear]['Jahr'].toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit})</span>`);
    }
    if (topHot) {
      bannerParts.push(`<span class="pill">☀️ Heißeste Saison: <b>${topHot.s} ${topHot.yr}</b> (+${topHot.a.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit})</span>`);
    }
    if (topCold) {
      bannerParts.push(`<span class="pill">❄️ Kälteste Saison: <b>${topCold.s} ${topCold.yr}</b> (${topCold.a.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit})</span>`);
    }
    banner.innerHTML = bannerParts.join('');

    // Build table HTML
    let rowsHtml = '';
    allYears.forEach(yr => {
      const rowCls = yr === warmestYear ? 'year-warmest' : (yr === coldestYear ? 'year-coldest' : '');
      let row = `<tr${rowCls ? ` class="${rowCls}"` : ''}><td class="year-label">${yr}</td>`;
      seasonOrder.forEach(s => {
        const a = anomGrid[yr][s];
        if (a === null) { row += `<td class="cell empty">–</td>`; return; }
        let extra = '';
        if (s !== 'Jahr') {
          const ex = seasonExtremes[s];
          if (yr === ex.hotYr)  extra = ' hot-record';
          if (yr === ex.coldYr) extra = (extra ? extra + ' ' : ' ') + 'cold-record';
        }
        const sign = a >= 0 ? '+' : '';
        const abs = seasonByYear[yr][s];
        const recordHint = recordEligibleYears.has(yr) ? '' : ' - unvollständiges/laufendes Jahr, nicht für Rekorde verwendet';
        const tip = `${s} ${yr}: ${fmt(abs, unit)} (Anomalie ${sign}${a.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit})${recordHint}`;
        row += `<td class="cell${extra}" style="background:${divColor(a)}" title="${tip}">${sign}${a.toLocaleString('de-DE',{maximumFractionDigits:1})}</td>`;
      });
      row += '</tr>';
      rowsHtml += row;
    });

    const card10 = document.createElement('div');
    card10.className = 'heatmap-card';
    card10.innerHTML = `
      <div class="chart-header"><h2>🍊 Saison-Anomalien: wärmstes/kältestes Jahr auf einen Blick</h2>
        <span class="unit-badge">Δ ${unit}</span></div>
      <div class="chart-hint" style="text-align:left;margin:6px 0 0;">
        Zeilen = Jahre, Spalten = Jahreszeiten (Met. Winter = Dez-Feb). Werte = Abweichung vom Saison-Mittel der Referenzperiode <b>${climateRefStart}-${climateRefEnd}</b>. Jahres-Waermerekord und Jahres-Kaelterekord pro Saison werden markiert; unvollständige oder laufende Jahre werden dafür ignoriert.
      </div>
      ${bannerParts.length ? '<div id="climSeasonBanner"></div>' : ''}
      <table class="heatmap" style="margin-top:12px;">
        <tr><th></th>${seasonOrder.map(s => `<th>${s}</th>`).join('')}</tr>
        ${rowsHtml}
      </table>
      <div class="heatmap-legend">
        <span>kälter</span>
        <span class="legend-bar diverging"></span>
        <span>wärmer</span>
        <span style="margin-left:14px;">□ Goldrand = Hitzerekord pro Saison · Cyanrand = Kälterekord</span>
      </div>`;
    container.appendChild(card10);
    if (bannerParts.length) {
      document.getElementById('climSeasonBanner').replaceWith(banner);
    }
  }

  // ----- Card 11 & 12: Tropennächte und Heiße Tage mit einstellbarem Schwellwert -----
  if (/°?\s*C/i.test(unit) || /temp/i.test(climateSensor)) {
    // Daily min/max collapsed across modules in mData
    const dailyTh = aggregateMinAvgMax(mData, 'daily');
    const dayAggTh = {};
    dailyTh.forEach(r => {
      const d = new Date(r.ts);
      const dk = `${d.getFullYear()}-${d.getMonth()}-${d.getDate()}`;
      if (!dayAggTh[dk]) dayAggTh[dk] = { year: d.getFullYear(), min: r.min, max: r.max };
      else {
        if (r.min < dayAggTh[dk].min) dayAggTh[dk].min = r.min;
        if (r.max > dayAggTh[dk].max) dayAggTh[dk].max = r.max;
      }
    });
    const thrAllYears = [...new Set(Object.values(dayAggTh).map(d => d.year))].sort();

    // Generic builder for one threshold-slider card
    const buildThresholdCard = (cfg) => {
      // cfg: { id, title, sliderId, valueId, chartId, color, min, max, step, init,
      //        compute(threshold) -> {years, counts}, formatLabel(threshold) }
      const card = document.createElement('div');
      card.className = 'chart-card';
      card.innerHTML = `
        <div class="chart-header"><h2>${cfg.title}</h2>
          <span class="unit-badge">Tage / Jahr</span></div>
        <div class="thr-slider-row">
          <label for="${cfg.sliderId}">${cfg.sliderLabel}</label>
          <input type="range" id="${cfg.sliderId}" min="${cfg.min}" max="${cfg.max}" step="${cfg.step}" value="${cfg.init}">
          <span class="thr-val" id="${cfg.valueId}">${cfg.formatLabel(cfg.init)}</span>
        </div>
        <div class="chart-wrap tall"><canvas id="${cfg.chartId}"></canvas></div>
        <div class="thr-slider-row"><span class="thr-info">${cfg.hint}</span></div>`;
      container.appendChild(card);

      const sliderEl = document.getElementById(cfg.sliderId);
      const valueEl  = document.getElementById(cfg.valueId);

      const makeData = (threshold) => {
        const counts = thrAllYears.map(y => 0);
        Object.values(dayAggTh).forEach(d => {
          if (cfg.match(d, threshold)) {
            const idx = thrAllYears.indexOf(d.year);
            if (idx >= 0) counts[idx]++;
          }
        });
        return counts;
      };

      const initData = makeData(cfg.init);
      const chart = new Chart(document.getElementById(cfg.chartId).getContext('2d'), {
        type: 'bar',
        data: {
          labels: thrAllYears,
          datasets: [{
            label: cfg.formatLabel(cfg.init),
            data: initData,
            backgroundColor: cfg.color + 'aa',
            borderColor: cfg.color,
            borderWidth: 1,
          }],
        },
        options: {
          responsive: true, maintainAspectRatio: false,
          scales: {
            x: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' } },
            y: { grid: { color: '#30363d' }, ticks: { color: '#8b949e' }, beginAtZero: true,
                 title: { display: true, text: 'Tage / Jahr', color: '#8b949e' } },
          },
          plugins: {
            legend: { labels: { color: '#e6edf3', boxWidth: 12, padding: 10 } },
            tooltip: { backgroundColor: '#161b22', borderColor: '#30363d', borderWidth: 1,
                       titleColor: '#e6edf3', bodyColor: '#8b949e',
                       callbacks: { label: ctx => ` ${ctx.dataset.label}: ${ctx.parsed.y} Tage` } },
          },
        },
      });
      climateCharts[cfg.id] = chart;

      sliderEl.addEventListener('input', () => {
        const t = +sliderEl.value;
        cfg.setGlobal(t);
        valueEl.textContent = cfg.formatLabel(t);
        chart.data.datasets[0].data = makeData(t);
        chart.data.datasets[0].label = cfg.formatLabel(t);
        chart.update('none');
      });
    };

    // Card 11: Tropennächte (Tmin > Schwellwert)
    buildThresholdCard({
      id: 'tropNights',
      title: '🌴 Tropennächte – Nächte mit Tmin über Schwellwert',
      sliderId: 'climTropSlider',
      sliderLabel: 'Schwellwert (Tmin >):',
      valueId: 'climTropVal',
      chartId: 'climTropChart',
      color: '#bc8cff',
      min: 12, max: 25, step: 0.5, init: climateTropThreshold,
      hint: 'Eine Tropennacht ist klassisch eine Nacht, in der das Tagesminimum nicht unter 20 °C fällt. Schieberegler einstellen, um eigene Grenzwerte zu prüfen (z. B. 18, 19, 20 °C).',
      formatLabel: t => `Tmin > ${t.toLocaleString('de-DE', {maximumFractionDigits:1})} °C`,
      match: (d, t) => d.min > t,
      setGlobal: t => { climateTropThreshold = t; },
    });

    // Card 12: Heiße Tage (Tmax > Schwellwert)
    buildThresholdCard({
      id: 'hotDays',
      title: '☀️ Heiße Tage – Tage mit Tmax über Schwellwert',
      sliderId: 'climHotSlider',
      sliderLabel: 'Schwellwert (Tmax >):',
      valueId: 'climHotVal',
      chartId: 'climHotChart',
      color: '#f85149',
      min: 20, max: 38, step: 0.5, init: climateHotThreshold,
      hint: 'Ein heißer Tag (Hitzetag) ist klassisch ein Tag mit Tagesmaximum ≥ 30 °C. Schieberegler einstellen, um eigene Grenzwerte zu prüfen (z. B. 25, 28, 30, 32 °C).',
      formatLabel: t => `Tmax > ${t.toLocaleString('de-DE', {maximumFractionDigits:1})} °C`,
      match: (d, t) => d.max > t,
      setGlobal: t => { climateHotThreshold = t; },
    });
  }
}

/* ── Streaks helper ── */
function computeStreaks(sortedDays, condFn) {
  const streaks = [];
  let cur = null;
  sortedDays.forEach(d => {
    if (condFn(d)) {
      if (!cur) cur = { start: d.ts, end: d.ts, days: 1, maxTemp: d.max, minTemp: d.min, dates: [d] };
      else { cur.end = d.ts; cur.days++; if (d.max > cur.maxTemp) cur.maxTemp = d.max; if (d.min < cur.minTemp) cur.minTemp = d.min; cur.dates.push(d); }
    } else {
      if (cur && cur.days >= 2) streaks.push(cur);
      cur = null;
    }
  });
  if (cur && cur.days >= 2) streaks.push(cur);
  return streaks.sort((a, b) => b.days - a.days);
}

/* ── Extremes: Hitzewellen, Kältephasen, Ausreißer ── */
function renderExtremes(raw) {
  const container = document.getElementById('extremesContainer');
  Object.values(extremeCharts).forEach(c => c.destroy());
  extremeCharts = {};
  container.innerHTML = '';

  const allSensors = [...new Set(raw.map(d => d.sensor))];
  const tempSensors = allSensors.filter(s => /°?\s*C/i.test(PAYLOAD.units[s] || '') || /temp/i.test(s));
  const sensors = tempSensors.length ? tempSensors : allSensors;
  if (!sensors.length) { container.innerHTML = '<div class="no-data">Keine Daten.</div>'; return; }
  if (!extremeSensor || !sensors.includes(extremeSensor)) extremeSensor = sensors[0];

  const sData = raw.filter(d => d.sensor === extremeSensor);
  const modules = ['(alle gewählten Module)', ...new Set(sData.map(d => d.module))].sort();
  if (!extremeModule || !modules.includes(extremeModule)) extremeModule = modules[0];
  const mData = extremeModule === '(alle gewählten Module)' ? sData : sData.filter(d => d.module === extremeModule);
  const unit = PAYLOAD.units[extremeSensor] || sData[0]?.unit || '';

  // Controls
  const ctrl = document.createElement('div');
  ctrl.className = 'trend-controls';
  ctrl.innerHTML = `
    <label>Sensor:</label>
    <select id="extSensorSel">${sensors.map(s => `<option ${s===extremeSensor?'selected':''}>${s}</option>`).join('')}</select>
    <label>Modul:</label>
    <select id="extModSel">${modules.map(m => `<option ${m===extremeModule?'selected':''}>${m}</option>`).join('')}</select>`;
  container.appendChild(ctrl);
  ctrl.querySelector('#extSensorSel').onchange = e => { extremeSensor = e.target.value; extremeModule = null; renderExtremes(raw); };
  ctrl.querySelector('#extModSel').onchange    = e => { extremeModule = e.target.value; renderExtremes(raw); };

  // Build daily min/max list
  const daily = aggregateMinAvgMax(mData, 'daily');
  const dayMap = {};
  daily.forEach(r => {
    const d = new Date(r.ts);
    const dk = `${d.getFullYear()}-${d.getMonth()}-${d.getDate()}`;
    if (!dayMap[dk]) dayMap[dk] = { ts: r.ts, year: d.getFullYear(), month: d.getMonth(), min: r.min, max: r.max, avg: r.avg };
    else { if (r.min < dayMap[dk].min) dayMap[dk].min = r.min; if (r.max > dayMap[dk].max) dayMap[dk].max = r.max; }
  });
  const dayList = Object.values(dayMap).sort((a, b) => a.ts - b.ts);

  if (!dayList.length) { container.innerHTML = '<div class="no-data">Keine Tagesdaten verfügbar.</div>'; return; }

  // ── Card 1: Längste Hitzewellen ──
  {
    const card = document.createElement('div');
    card.className = 'chart-card';
    card.innerHTML = `
      <div class="chart-header"><h2>🔥 Längste Hitzewellen (Top 15)</h2>
        <span class="unit-badge">Tage</span></div>
      <div class="thr-slider-row">
        <label for="extHeatThr">Schwellwert (Tmax ≥):</label>
        <input type="range" id="extHeatThr" min="20" max="38" step="0.5" value="${extremeHeatThr}">
        <span class="thr-val" id="extHeatThrVal">${extremeHeatThr.toLocaleString('de-DE',{maximumFractionDigits:1})} ${unit}</span>
      </div>
      <div class="chart-wrap tall"><canvas id="extHeatChart"></canvas></div>
      <div id="extHeatTable" style="margin-top:12px;"></div>`;
    container.appendChild(card);

    const renderHeat = (thr) => {
      const streaks = computeStreaks(dayList, d => d.max >= thr);
      const top = streaks.slice(0, 15);
      if (extremeCharts.heat) extremeCharts.heat.destroy();
      extremeCharts.heat = new Chart(document.getElementById('extHeatChart').getContext('2d'), {
        type: 'bar',
        data: {
          labels: top.map(s => fmtDay(s.start)),
          datasets: [{ label: `Dauer (Tmax ≥ ${thr.toLocaleString('de-DE',{maximumFractionDigits:1})} ${unit})`,
            data: top.map(s => s.days),
            backgroundColor: top.map((_, i) => `rgba(248,81,73,${Math.max(0.35, 1 - i*0.045)})`),
            borderColor: '#f85149', borderWidth: 1 }],
        },
        options: {
          indexAxis: 'y', responsive: true, maintainAspectRatio: false,
          scales: {
            x: { grid:{color:'#30363d'}, ticks:{color:'#8b949e'}, title:{display:true,text:'Dauer (Tage)',color:'#8b949e'}, beginAtZero: true },
            y: { grid:{color:'#30363d'}, ticks:{color:'#8b949e', font:{size:11}} },
          },
          plugins: {
            legend: { labels:{color:'#e6edf3',boxWidth:12} },
            tooltip: { backgroundColor:'#161b22', borderColor:'#30363d', borderWidth:1, titleColor:'#e6edf3', bodyColor:'#8b949e',
              callbacks: { label: ctx => ` ${ctx.parsed.x} Tage`,
                afterLabel: ctx => { const s=top[ctx.dataIndex]; return [`  bis: ${fmtDay(s.end)}`,`  Tmax: ${fmt(s.maxTemp,unit)}`]; } } },
          },
        },
      });
      const el = document.getElementById('extHeatTable');
      if (!top.length) { el.innerHTML = '<div class="no-data">Keine Hitzewellen gefunden.</div>'; return; }
      el.innerHTML = `<table class="rec-table">
        <tr><th>#</th><th>Von</th><th>Bis</th><th style="text-align:right">Tage</th><th style="text-align:right">Tmax</th></tr>
        ${top.map((s,i)=>`<tr><td>${i+1}</td><td>${fmtDay(s.start)}</td><td>${fmtDay(s.end)}</td><td class="val max">${s.days}</td><td class="val max">${fmt(s.maxTemp,unit)}</td></tr>`).join('')}
      </table>`;
    };
    renderHeat(extremeHeatThr);
    document.getElementById('extHeatThr').addEventListener('input', e => {
      extremeHeatThr = +e.target.value;
      document.getElementById('extHeatThrVal').textContent = `${extremeHeatThr.toLocaleString('de-DE',{maximumFractionDigits:1})} ${unit}`;
      renderHeat(extremeHeatThr);
    });
  }

  // ── Card 2: Längste Kältephasen ──
  {
    const card = document.createElement('div');
    card.className = 'chart-card';
    card.innerHTML = `
      <div class="chart-header"><h2>❄️ Längste Kältephasen (Top 15)</h2>
        <span class="unit-badge">Tage</span></div>
      <div class="thr-slider-row">
        <label for="extColdThr">Schwellwert (Tmax &lt;):</label>
        <input type="range" id="extColdThr" min="-15" max="15" step="0.5" value="${extremeColdThr}">
        <span class="thr-val" id="extColdThrVal">${extremeColdThr.toLocaleString('de-DE',{maximumFractionDigits:1})} ${unit}</span>
      </div>
      <div class="chart-wrap tall"><canvas id="extColdChart"></canvas></div>
      <div id="extColdTable" style="margin-top:12px;"></div>`;
    container.appendChild(card);

    const renderCold = (thr) => {
      const streaks = computeStreaks(dayList, d => d.max < thr);
      const top = streaks.slice(0, 15);
      if (extremeCharts.cold) extremeCharts.cold.destroy();
      extremeCharts.cold = new Chart(document.getElementById('extColdChart').getContext('2d'), {
        type: 'bar',
        data: {
          labels: top.map(s => fmtDay(s.start)),
          datasets: [{ label: `Dauer (Tmax < ${thr.toLocaleString('de-DE',{maximumFractionDigits:1})} ${unit})`,
            data: top.map(s => s.days),
            backgroundColor: top.map((_, i) => `rgba(88,166,255,${Math.max(0.35, 1 - i*0.045)})`),
            borderColor: '#58a6ff', borderWidth: 1 }],
        },
        options: {
          indexAxis: 'y', responsive: true, maintainAspectRatio: false,
          scales: {
            x: { grid:{color:'#30363d'}, ticks:{color:'#8b949e'}, title:{display:true,text:'Dauer (Tage)',color:'#8b949e'}, beginAtZero: true },
            y: { grid:{color:'#30363d'}, ticks:{color:'#8b949e', font:{size:11}} },
          },
          plugins: {
            legend: { labels:{color:'#e6edf3',boxWidth:12} },
            tooltip: { backgroundColor:'#161b22', borderColor:'#30363d', borderWidth:1, titleColor:'#e6edf3', bodyColor:'#8b949e',
              callbacks: { label: ctx => ` ${ctx.parsed.x} Tage`,
                afterLabel: ctx => { const s=top[ctx.dataIndex]; return [`  bis: ${fmtDay(s.end)}`,`  Tmin: ${fmt(s.minTemp,unit)}`]; } } },
          },
        },
      });
      const el = document.getElementById('extColdTable');
      if (!top.length) { el.innerHTML = '<div class="no-data">Keine Kältephasen gefunden.</div>'; return; }
      el.innerHTML = `<table class="rec-table">
        <tr><th>#</th><th>Von</th><th>Bis</th><th style="text-align:right">Tage</th><th style="text-align:right">Tmin</th></tr>
        ${top.map((s,i)=>`<tr><td>${i+1}</td><td>${fmtDay(s.start)}</td><td>${fmtDay(s.end)}</td><td class="val min">${s.days}</td><td class="val min">${fmt(s.minTemp,unit)}</td></tr>`).join('')}
      </table>`;
    };
    renderCold(extremeColdThr);
    document.getElementById('extColdThr').addEventListener('input', e => {
      extremeColdThr = +e.target.value;
      document.getElementById('extColdThrVal').textContent = `${extremeColdThr.toLocaleString('de-DE',{maximumFractionDigits:1})} ${unit}`;
      renderCold(extremeColdThr);
    });
  }

  // ── Cards 3+4: Monatliche Ausreißer (z-Score) ──
  {
    const dailyAvg = aggregateData(mData, 'daily');
    const byMonth = {};
    dailyAvg.forEach(d => {
      const m = new Date(d.ts).getMonth();
      if (!byMonth[m]) byMonth[m] = [];
      byMonth[m].push(d.value);
    });
    const monthStats = {};
    for (let m = 0; m < 12; m++) {
      const vs = byMonth[m] || [];
      if (!vs.length) { monthStats[m] = { mean: null, std: 1 }; continue; }
      const mean = vs.reduce((a,b)=>a+b,0)/vs.length;
      const std  = Math.sqrt(vs.reduce((s,v)=>s+(v-mean)*(v-mean),0)/vs.length) || 1;
      monthStats[m] = { mean, std };
    }
    const zScored = dailyAvg.map(d => {
      const m = new Date(d.ts).getMonth();
      const { mean, std } = monthStats[m];
      if (mean === null) return null;
      return { ts: d.ts, value: d.value, month: m, z: (d.value - mean) / std, mean, std };
    }).filter(Boolean);

    const hotOutliers  = [...zScored].sort((a,b) => b.z - a.z).slice(0, 15);
    const coldOutliers = [...zScored].sort((a,b) => a.z - b.z).slice(0, 15);
    const monthNames   = ['Jan','Feb','Mär','Apr','Mai','Jun','Jul','Aug','Sep','Okt','Nov','Dez'];
    const maxHotZ      = Math.max(...hotOutliers.map(d => d.z)) || 1;
    const maxColdZAbs  = Math.max(...coldOutliers.map(d => Math.abs(d.z))) || 1;

    // Card 3: Warm outliers
    const card3 = document.createElement('div');
    card3.className = 'chart-card';
    card3.innerHTML = `
      <div class="chart-header"><h2>🌡️ Monatlich ungewöhnlichste Hitzetage – Top 15 Ausreißer nach oben</h2>
        <span class="unit-badge">z-Score</span></div>
      <div class="chart-wrap tall"><canvas id="extHotOutliers"></canvas></div>
      <div class="chart-hint">z-Score = Abweichung in Standardabweichungen vom jeweiligen Monats-Mittel. Hoher Wert = für diesen Monat besonders ungewöhnlich warm.</div>
      <div id="extHotTable" style="margin-top:12px;"></div>`;
    container.appendChild(card3);

    extremeCharts.hotOut = new Chart(document.getElementById('extHotOutliers').getContext('2d'), {
      type: 'bar',
      data: {
        labels: hotOutliers.map(d => fmtDay(d.ts)),
        datasets: [{ label: 'z-Score (Wärme)', data: hotOutliers.map(d => Math.round(d.z*100)/100),
          backgroundColor: hotOutliers.map(d => `rgba(248,81,73,${Math.min(1, 0.35 + d.z/maxHotZ*0.65)})`),
          borderColor: '#f85149', borderWidth: 1 }],
      },
      options: {
        indexAxis: 'y', responsive: true, maintainAspectRatio: false,
        scales: {
          x: { grid:{color:'#30363d'}, ticks:{color:'#8b949e'}, title:{display:true,text:'z-Score (σ)',color:'#8b949e'}, beginAtZero: true },
          y: { grid:{color:'#30363d'}, ticks:{color:'#8b949e', font:{size:11}} },
        },
        plugins: {
          legend: { display: false },
          tooltip: { backgroundColor:'#161b22', borderColor:'#30363d', borderWidth:1, titleColor:'#e6edf3', bodyColor:'#8b949e',
            callbacks: { label: ctx => ` z = +${ctx.parsed.x.toLocaleString('de-DE',{maximumFractionDigits:2})}σ`,
              afterLabel: ctx => { const d=hotOutliers[ctx.dataIndex]; return [`  Tagesmittel: ${fmt(d.value,unit)}`,`  Monats-Ø: ${fmt(d.mean,unit)} ± ${d.std.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}`,`  Monat: ${monthNames[d.month]}`]; } } },
        },
      },
    });
    document.getElementById('extHotTable').innerHTML = `<table class="rec-table">
      <tr><th>#</th><th>Datum</th><th>Monat</th><th style="text-align:right">Tagesmittel</th><th style="text-align:right">Monats-Ø</th><th style="text-align:right">z-Score</th></tr>
      ${hotOutliers.map((d,i)=>`<tr><td>${i+1}</td><td>${fmtDay(d.ts)}</td><td>${monthNames[d.month]}</td><td class="val max">${fmt(d.value,unit)}</td><td class="val">${fmt(d.mean,unit)}</td><td class="val max">+${d.z.toLocaleString('de-DE',{maximumFractionDigits:2})}σ</td></tr>`).join('')}
    </table>`;

    // Card 4: Cold outliers
    const card4 = document.createElement('div');
    card4.className = 'chart-card';
    card4.innerHTML = `
      <div class="chart-header"><h2>❄️ Monatlich ungewöhnlichste Kältetage – Top 15 Ausreißer nach unten</h2>
        <span class="unit-badge">z-Score</span></div>
      <div class="chart-wrap tall"><canvas id="extColdOutliers"></canvas></div>
      <div class="chart-hint">Negativer z-Score = für den Monat besonders ungewöhnlich kalt.</div>
      <div id="extColdTable2" style="margin-top:12px;"></div>`;
    container.appendChild(card4);

    extremeCharts.coldOut = new Chart(document.getElementById('extColdOutliers').getContext('2d'), {
      type: 'bar',
      data: {
        labels: coldOutliers.map(d => fmtDay(d.ts)),
        datasets: [{ label: 'z-Score (Kälte)', data: coldOutliers.map(d => Math.round(d.z*100)/100),
          backgroundColor: coldOutliers.map(d => `rgba(88,166,255,${Math.min(1, 0.35 + Math.abs(d.z)/maxColdZAbs*0.65)})`),
          borderColor: '#58a6ff', borderWidth: 1 }],
      },
      options: {
        indexAxis: 'y', responsive: true, maintainAspectRatio: false,
        scales: {
          x: { grid:{color:'#30363d'}, ticks:{color:'#8b949e'}, title:{display:true,text:'z-Score (σ)',color:'#8b949e'} },
          y: { grid:{color:'#30363d'}, ticks:{color:'#8b949e', font:{size:11}} },
        },
        plugins: {
          legend: { display: false },
          tooltip: { backgroundColor:'#161b22', borderColor:'#30363d', borderWidth:1, titleColor:'#e6edf3', bodyColor:'#8b949e',
            callbacks: { label: ctx => ` z = ${ctx.parsed.x.toLocaleString('de-DE',{maximumFractionDigits:2})}σ`,
              afterLabel: ctx => { const d=coldOutliers[ctx.dataIndex]; return [`  Tagesmittel: ${fmt(d.value,unit)}`,`  Monats-Ø: ${fmt(d.mean,unit)} ± ${d.std.toLocaleString('de-DE',{maximumFractionDigits:2})} ${unit}`,`  Monat: ${monthNames[d.month]}`]; } } },
        },
      },
    });
    document.getElementById('extColdTable2').innerHTML = `<table class="rec-table">
      <tr><th>#</th><th>Datum</th><th>Monat</th><th style="text-align:right">Tagesmittel</th><th style="text-align:right">Monats-Ø</th><th style="text-align:right">z-Score</th></tr>
      ${coldOutliers.map((d,i)=>`<tr><td>${i+1}</td><td>${fmtDay(d.ts)}</td><td>${monthNames[d.month]}</td><td class="val min">${fmt(d.value,unit)}</td><td class="val">${fmt(d.mean,unit)}</td><td class="val min">${d.z.toLocaleString('de-DE',{maximumFractionDigits:2})}σ</td></tr>`).join('')}
    </table>`;

    // Card 5: Scatter aller Ausreißer (|z|>2) pro Monat
    const card5 = document.createElement('div');
    card5.className = 'chart-card';
    card5.innerHTML = `
      <div class="chart-header"><h2>📊 Ausreißer-Übersicht pro Monat (|z| &gt; 2σ)</h2>
        <span class="unit-badge">z-Score</span></div>
      <div class="chart-wrap tall"><canvas id="extMonthScatter"></canvas></div>
      <div class="chart-hint">Jeder Punkt = 1 Tag mit |z| > 2 (mehr als 2 Standardabweichungen vom Monats-Mittel). Rot = wärmer, Blau = kälter als erwartet. Hover für Datum und Wert.</div>`;
    container.appendChild(card5);

    const outliersFlat = zScored.filter(d => Math.abs(d.z) > 2);
    extremeCharts.scatter = new Chart(document.getElementById('extMonthScatter').getContext('2d'), {
      type: 'scatter',
      data: {
        datasets: [
          { label: 'Wärmer als normal (z > 2σ)',
            data: outliersFlat.filter(d => d.z > 0).map(d => ({ x: monthNames[d.month], y: Math.round(d.z*100)/100, ts: d.ts, value: d.value, month: d.month })),
            backgroundColor: 'rgba(248,81,73,0.7)', borderColor: '#f85149', pointRadius: 5, pointHoverRadius: 7 },
          { label: 'Kälter als normal (z < −2σ)',
            data: outliersFlat.filter(d => d.z < 0).map(d => ({ x: monthNames[d.month], y: Math.round(d.z*100)/100, ts: d.ts, value: d.value, month: d.month })),
            backgroundColor: 'rgba(88,166,255,0.7)', borderColor: '#58a6ff', pointRadius: 5, pointHoverRadius: 7 },
        ],
      },
      options: {
        responsive: true, maintainAspectRatio: false,
        scales: {
          x: { type: 'category', labels: monthNames, grid:{color:'#30363d'}, ticks:{color:'#8b949e'} },
          y: { grid:{color:'#30363d'}, ticks:{color:'#8b949e'}, title:{display:true,text:'z-Score (σ)',color:'#8b949e'} },
        },
        plugins: {
          legend: { labels:{color:'#e6edf3',boxWidth:12} },
          tooltip: { backgroundColor:'#161b22', borderColor:'#30363d', borderWidth:1, titleColor:'#e6edf3', bodyColor:'#8b949e',
            callbacks: { title: ctx => fmtDay(ctx[0].raw.ts),
              label: ctx => ` z = ${ctx.parsed.y.toLocaleString('de-DE',{maximumFractionDigits:2})}σ  ·  ${fmt(ctx.raw.value, unit)}` } },
        },
      },
    });
  }

  // ── Card 6: Timeline mit markierten Hitze- und Kältephasen ──
  {
    const card6 = document.createElement('div');
    card6.className = 'chart-card';
    card6.innerHTML = `
      <div class="chart-header"><h2>📅 Tages-Extrema im Zeitverlauf – Hitze- und Kältephasen markiert</h2>
        <span class="unit-badge">${unit}</span></div>
      <div class="chart-wrap tall"><canvas id="extTimeline"></canvas></div>
      <div class="chart-hint">Tagesmax (rot) und Tagesmin (blau). Orangene Punkte = Hitzewellen-Tage (Tmax ≥ Schwellwert), Cyanfarbene Punkte = Kältephasen-Tage. Scrollen/Ziehen zum Zoomen.</div>`;
    container.appendChild(card6);

    const heatSet = new Set();
    const coldSet = new Set();
    computeStreaks(dayList, d => d.max >= extremeHeatThr).forEach(s => s.dates.forEach(d => heatSet.add(d.ts)));
    computeStreaks(dayList, d => d.max < extremeColdThr).forEach(s => s.dates.forEach(d => coldSet.add(d.ts)));

    extremeCharts.timeline = new Chart(document.getElementById('extTimeline').getContext('2d'), {
      type: 'line',
      data: {
        datasets: [
          { label: 'Tagesmax', data: dayList.map(d=>({x:d.ts,y:d.max})),
            borderColor:'#f8514966', backgroundColor:'transparent', borderWidth:1.2, pointRadius:0, tension:0.2 },
          { label: 'Tagesmin', data: dayList.map(d=>({x:d.ts,y:d.min})),
            borderColor:'#58a6ff66', backgroundColor:'transparent', borderWidth:1.2, pointRadius:0, tension:0.2 },
          { label: `Hitzewelle (≥${extremeHeatThr}°C)`, type:'scatter',
            data: dayList.filter(d=>heatSet.has(d.ts)).map(d=>({x:d.ts,y:d.max})),
            backgroundColor:'#f59e0b', borderColor:'#f59e0b', pointRadius:3, pointHoverRadius:5 },
          { label: `Kältephase (<${extremeColdThr}°C)`, type:'scatter',
            data: dayList.filter(d=>coldSet.has(d.ts)).map(d=>({x:d.ts,y:d.min})),
            backgroundColor:'#39c5cf', borderColor:'#39c5cf', pointRadius:3, pointHoverRadius:5 },
        ],
      },
      options: commonChartOpts(unit, true),
    });
  }
}

/* ── Indoor / Raumklima-Analysen ── */
let indoorCharts = {};
let indoorModule = null, outdoorModuleInd = null;

function dewPoint(t, rh) {
  if (!rh || rh <= 0 || rh > 100) return null;
  const a = 17.625, b = 243.04;
  const gamma = Math.log(rh / 100) + a * t / (b + t);
  return b * gamma / (a - gamma);
}

function absoluteHumidity(t, rh) {
  return 6.112 * Math.exp(17.67 * t / (t + 243.5)) * rh * 2.1674 / (273.15 + t);
}

function heatIndexC(t, rh) {
  if (t < 26 || rh < 40) return t;
  return -8.78469475556 + 1.61139411*t + 2.33854883889*rh
       - 0.14611605*t*rh - 0.012308094*t*t - 0.016424828*rh*rh
       + 0.002211732*t*t*rh + 0.00072546*t*rh*rh - 0.000003582*t*t*rh*rh;
}

function comfortScoreInd(t, rh, co2) {
  let wSum = 0, sSum = 0;
  if (t !== null && !isNaN(t)) {
    const w = 0.3; let s = 0;
    if (t >= 20 && t <= 23) s = 100;
    else if (t >= 18 && t < 20) s = 60 + (t-18)*20;
    else if (t > 23 && t <= 26) s = 60 + (26-t)*13.3;
    else if (t < 18) s = Math.max(0, 60-(18-t)*15);
    else s = Math.max(0, 60-(t-26)*15);
    wSum += w; sSum += s * w;
  }
  if (rh !== null && !isNaN(rh)) {
    const w = 0.3; let s = 0;
    if (rh >= 40 && rh <= 60) s = 100;
    else if (rh >= 30 && rh < 40) s = (rh-30)*10;
    else if (rh > 60 && rh <= 70) s = (70-rh)*10;
    wSum += w; sSum += s * w;
  }
  if (co2 !== null && !isNaN(co2)) {
    const w = 0.4; let s = 0;
    if (co2 < 800) s = 100;
    else if (co2 < 1000) s = 100-(co2-800)/2;
    else if (co2 < 1400) s = Math.max(0, 50-(co2-1000)/8);
    wSum += w; sSum += s * w;
  }
  return wSum > 0 ? sSum / wSum : null;
}

function renderIndoor(raw) {
  const container = document.getElementById('indoorContainer');
  Object.values(indoorCharts).forEach(c => c.destroy());
  indoorCharts = {};
  container.innerHTML = '';

  const modules = [...new Set(raw.map(d => d.module))].sort();
  if (!modules.length) { container.innerHTML = '<div class="no-data">Keine Daten.</div>'; return; }

  const isTempD = d => /°?\s*C/i.test(d.unit) || /temp/i.test(d.sensor);
  const isHumD  = d => d.unit === '%' || /hum|feuch/i.test(d.sensor);
  const isCO2D  = d => /ppm/i.test(d.unit) || /co2/i.test(d.sensor);

  const tempSensors = [...new Set(raw.filter(isTempD).map(d => d.sensor))];
  const humSensors  = [...new Set(raw.filter(isHumD).map(d => d.sensor))];
  const co2Sensors  = [...new Set(raw.filter(isCO2D).map(d => d.sensor))];

  const co2Mods = co2Sensors.length ? [...new Set(raw.filter(isCO2D).map(d => d.module))] : [];
  if (!indoorModule || !modules.includes(indoorModule)) indoorModule = co2Mods[0] || modules[0];
  if (!outdoorModuleInd || !modules.includes(outdoorModuleInd))
    outdoorModuleInd = modules.find(m => m !== indoorModule) || modules[0];

  const ctrl = document.createElement('div');
  ctrl.className = 'trend-controls';
  ctrl.innerHTML = `
    <label>🏠 Innenraum-Modul:</label>
    <select id="indModSel">${modules.map(m=>`<option ${m===indoorModule?'selected':''}>${m}</option>`).join('')}</select>
    <label>🌤️ Außen-Modul:</label>
    <select id="outModSel">${modules.map(m=>`<option ${m===outdoorModuleInd?'selected':''}>${m}</option>`).join('')}</select>`;
  container.appendChild(ctrl);
  ctrl.querySelector('#indModSel').onchange = e => { indoorModule = e.target.value; renderIndoor(raw); };
  ctrl.querySelector('#outModSel').onchange = e => { outdoorModuleInd = e.target.value; renderIndoor(raw); };

  const inData  = raw.filter(d => d.module === indoorModule);
  const outData = raw.filter(d => d.module === outdoorModuleInd);

  const inTempSen  = tempSensors.find(s => inData.some(d => d.sensor === s));
  const inHumSen   = humSensors.find(s => inData.some(d => d.sensor === s));
  const inCO2Sen   = co2Sensors.find(s => inData.some(d => d.sensor === s));
  const outTempSen = tempSensors.find(s => outData.some(d => d.sensor === s));
  const outHumSen  = humSensors.find(s => outData.some(d => d.sensor === s));

  const inTempH  = inTempSen  ? aggregateData(inData.filter(d=>d.sensor===inTempSen),  'hourly') : [];
  const inHumH   = inHumSen   ? aggregateData(inData.filter(d=>d.sensor===inHumSen),   'hourly') : [];
  const inCO2H   = inCO2Sen   ? aggregateData(inData.filter(d=>d.sensor===inCO2Sen),   'hourly') : [];
  const outTempH = outTempSen ? aggregateData(outData.filter(d=>d.sensor===outTempSen),'hourly') : [];
  const outHumH  = outHumSen  ? aggregateData(outData.filter(d=>d.sensor===outHumSen), 'hourly') : [];

  const mkMap = arr => new Map(arr.map(d=>[d.ts,d.value]));
  const inTempMap=mkMap(inTempH), inHumMap=mkMap(inHumH), inCO2Map=mkMap(inCO2H);
  const outTempMap=mkMap(outTempH), outHumMap=mkMap(outHumH);

  const allTs = [...new Set([...inTempH,...inHumH,...inCO2H].map(d=>d.ts))].sort((a,b)=>a-b);

  const derived = allTs.map(ts => {
    const t    = inTempMap.get(ts)  ?? null;
    const rh   = inHumMap.get(ts)   ?? null;
    const co2  = inCO2Map.get(ts)   ?? null;
    const tOut = outTempMap.get(ts) ?? null;
    const rhOut= outHumMap.get(ts)  ?? null;
    const dp    = (t!==null&&rh!==null) ? Math.round((dewPoint(t,rh)??0)*10)/10 : null;
    const ah    = (t!==null&&rh!==null) ? Math.round(absoluteHumidity(t,rh)*10)/10 : null;
    const hi    = (t!==null&&rh!==null) ? Math.round(heatIndexC(t,rh)*10)/10 : null;
    const dpOut = (tOut!==null&&rhOut!==null) ? Math.round((dewPoint(tOut,rhOut)??0)*10)/10 : null;
    const ahOut = (tOut!==null&&rhOut!==null) ? Math.round(absoluteHumidity(tOut,rhOut)*10)/10 : null;
    const cs    = comfortScoreInd(t, rh, co2);
    return { ts, t, rh, co2, tOut, rhOut, dp, ah, hi, dpOut, ahOut, cs };
  });

  const latest = [...derived].reverse().find(d=>d.t!==null||d.rh!==null||d.co2!==null) || {};

  /* ── Cockpit ── */
  const INF = 1e9;
  const mkCard = (icon, label, val, unit, lo, hi2, zones) => {
    if (val===null||val===undefined||isNaN(val)) return `
      <div class="cockpit-card ck-na">
        <div class="ck-icon">${icon}</div><div class="ck-label">${label}</div>
        <div class="ck-val">–</div>
        <div class="ck-bar-bg"><div class="ck-bar-fill" style="width:0%"></div></div>
        <div class="ck-status">Kein Sensor</div></div>`;
    let cls='ck-ok', st='OK';
    for(const z of zones){if(val>=z.lo&&val<z.hi){cls='ck-'+z.c;st=z.t;break;}}
    const pct=Math.min(100,Math.max(0,(val-lo)/(hi2-lo)*100)).toFixed(1);
    return `
      <div class="cockpit-card ${cls}">
        <div class="ck-icon">${icon}</div><div class="ck-label">${label}</div>
        <div class="ck-val">${Number(val).toLocaleString('de-DE',{maximumFractionDigits:1})} ${unit}</div>
        <div class="ck-bar-bg"><div class="ck-bar-fill" style="width:${pct}%"></div></div>
        <div class="ck-status">${st}</div></div>`;
  };

  const cockpit = document.createElement('div');
  cockpit.className = 'cockpit-grid';
  cockpit.innerHTML = [
    mkCard('🌡️','Temperatur',   latest.t,  '°C',  5,  35, [{lo:-INF,hi:15,c:'bad',t:'❄️ Zu kalt'},{lo:15,hi:18,c:'warn',t:'Kühl'},{lo:18,hi:24,c:'ok',t:'✅ Behaglich'},{lo:24,hi:26,c:'warn',t:'Warm'},{lo:26,hi:INF,c:'bad',t:'🔥 Zu warm'}]),
    mkCard('💧','Feuchte',       latest.rh, '%',   0, 100, [{lo:-INF,hi:30,c:'bad',t:'🏜️ Sehr trocken'},{lo:30,hi:40,c:'warn',t:'Trocken'},{lo:40,hi:60,c:'ok',t:'✅ Ideal'},{lo:60,hi:70,c:'warn',t:'Feucht'},{lo:70,hi:INF,c:'bad',t:'💦 Zu feucht'}]),
    mkCard('🌿','CO₂',          latest.co2,'ppm',300,2500, [{lo:-INF,hi:800,c:'ok',t:'✅ Frische Luft'},{lo:800,hi:1000,c:'ok',t:'Gut'},{lo:1000,hi:1400,c:'warn',t:'⚠️ Lüften!'},{lo:1400,hi:2000,c:'bad',t:'😮 Schlecht'},{lo:2000,hi:INF,c:'bad',t:'🚨 Kritisch'}]),
    mkCard('🌫️','Taupunkt',    latest.dp, '°C',-15,  30, [{lo:-INF,hi:0,c:'ok',t:'Sehr trocken'},{lo:0,hi:10,c:'ok',t:'✅ Angenehm'},{lo:10,hi:16,c:'ok',t:'Komfortabel'},{lo:16,hi:18,c:'warn',t:'Leicht feucht'},{lo:18,hi:21,c:'warn',t:'⚠️ Schwül'},{lo:21,hi:INF,c:'bad',t:'🥵 Sehr schwül'}]),
    mkCard('🌊','Abs. Feuchte', latest.ah, 'g/m³',0,  20, [{lo:-INF,hi:4,c:'warn',t:'Trocken'},{lo:4,hi:7,c:'ok',t:'OK'},{lo:7,hi:12,c:'ok',t:'✅ Ideal (7–12)'},{lo:12,hi:17,c:'warn',t:'Feucht'},{lo:17,hi:INF,c:'bad',t:'💦 Sehr feucht'}]),
    latest.cs!==null&&latest.cs!==undefined ? `
      <div class="cockpit-card ${latest.cs>=70?'ck-ok':latest.cs>=40?'ck-warn':'ck-bad'}">
        <div class="ck-icon">🏠</div><div class="ck-label">Wohlfühl-Score</div>
        <div class="ck-val">${Math.round(latest.cs)} / 100</div>
        <div class="ck-bar-bg"><div class="ck-bar-fill" style="width:${latest.cs.toFixed(1)}%"></div></div>
        <div class="ck-status">${latest.cs>=70?'✅ Behaglich':latest.cs>=40?'⚠️ Mäßig':'❌ Unbehaglich'}</div></div>` : '',
  ].join('');
  container.appendChild(cockpit);

  /* Stats pills */
  {
    const tTot=derived.filter(d=>d.t!==null).length, tOK=derived.filter(d=>d.t!==null&&d.t>=18&&d.t<=24).length;
    const rTot=derived.filter(d=>d.rh!==null).length, rOK=derived.filter(d=>d.rh!==null&&d.rh>=40&&d.rh<=60).length;
    const cTot=derived.filter(d=>d.co2!==null).length, cOK=derived.filter(d=>d.co2!==null&&d.co2<1000).length;
    const scVals=derived.filter(d=>d.cs!==null).map(d=>d.cs);
    const meanCS=scVals.length?scVals.reduce((a,b)=>a+b,0)/scVals.length:null;
    const mkPill=(txt,pct,t)=>{ const cls=pct>=t[0]?'good':pct>=t[1]?'warn':'bad'; return `<span class="comfort-pill ${cls}">${txt}: <b>${Math.round(pct)} %</b></span>`; };
    const pills=document.createElement('div'); pills.className='comfort-info';
    pills.innerHTML=[
      tTot?mkPill('🌡️ Behagliche Temp (18–24°C)',tOK/tTot*100,[70,40]):'',
      rTot?mkPill('💧 Ideale Feuchte (40–60%)',rOK/rTot*100,[70,40]):'',
      cTot?mkPill('🌿 CO₂ &lt; 1000 ppm',cOK/cTot*100,[80,50]):'',
      meanCS!==null?`<span class="comfort-pill ${meanCS>=70?'good':meanCS>=40?'warn':'bad'}">🏠 Ø Wohlfühl-Score: <b>${Math.round(meanCS)}/100</b></span>`:'',
    ].join('');
    container.appendChild(pills);
  }

  /* Chart 1: Taupunkt */
  if (inTempSen && inHumSen) {
    const card=document.createElement('div'); card.className='chart-card';
    card.innerHTML=`<div class="chart-header"><h2>🌫️ Taupunkt (innen) vs. Außentemperatur – Kondensationsrisiko</h2><span class="unit-badge">°C</span></div>
      <div class="chart-wrap tall"><canvas id="indDewChart"></canvas></div>
      <div class="chart-hint">Wenn Außen-/Wandtemperatur unter den Taupunkt fällt → Kondenswasser / Schimmelrisiko. Berechnung nach Magnus-Formel (WMO). Tooltip zeigt Warnung bei Unterschreitung.</div>`;
    container.appendChild(card);
    const dpPts=derived.filter(d=>d.dp!==null).map(d=>({x:d.ts,y:d.dp}));
    const tIPts=derived.filter(d=>d.t!==null).map(d=>({x:d.ts,y:d.t}));
    const tOPts=outTempH.map(d=>({x:d.ts,y:d.value}));
    const dsDew=[
      {label:'Taupunkt Innen',data:dpPts,borderColor:'#bc8cff',backgroundColor:'#bc8cff11',borderWidth:2,pointRadius:0,tension:0.3,fill:false},
      {label:`Temp. Innen (${indoorModule})`,data:tIPts,borderColor:'#4dc9f6',backgroundColor:'transparent',borderWidth:1.5,pointRadius:0,tension:0.3,fill:false},
    ];
    if(tOPts.length) dsDew.push({label:`Temp. Außen (${outdoorModuleInd})`,data:tOPts,borderColor:'#f59e0b',backgroundColor:'transparent',borderWidth:1.5,pointRadius:0,tension:0.3,fill:false,borderDash:[5,3]});
    indoorCharts.dew=new Chart(document.getElementById('indDewChart').getContext('2d'),{
      type:'line', data:{datasets:dsDew},
      options:{...commonChartOpts('°C',true),
        plugins:{...commonChartOpts('°C',true).plugins,
          tooltip:{backgroundColor:'#161b22',borderColor:'#30363d',borderWidth:1,titleColor:'#e6edf3',bodyColor:'#8b949e',
            callbacks:{
              label:ctx=>` ${ctx.dataset.label}: ${ctx.parsed.y?.toLocaleString('de-DE',{maximumFractionDigits:1})} °C`,
              afterBody:items=>{
                const dp=items.find(i=>i.dataset.label.includes('Taupunkt'))?.parsed.y;
                const tO=items.find(i=>i.dataset.label.includes('Außen'))?.parsed.y;
                return(dp!==undefined&&tO!==undefined&&tO<dp)?['⚠️ Kondensationsrisiko bei diesen Bedingungen!']:[];
              },
            },
          },
        },
      },
    });
  }

  /* Chart 2: CO2 mit Ampelzonen */
  if (inCO2Sen) {
    const card=document.createElement('div'); card.className='chart-card';
    card.innerHTML=`<div class="chart-header"><h2>🌿 CO₂-Verlauf mit Luftqualitäts-Ampel</h2><span class="unit-badge">ppm</span></div>
      <div class="chart-wrap tall"><canvas id="indCO2Chart"></canvas></div>
      <div class="chart-hint"><span style="color:var(--green)">■ &lt;800 Frische Luft</span> &nbsp; <span style="color:var(--orange)">■ 800–1400 Lüften empfohlen</span> &nbsp; <span style="color:var(--red)">■ &gt;1400 Schlechte Luft</span></div>`;
    container.appendChild(card);
    const tsF=inCO2H[0]?.ts, tsL=inCO2H[inCO2H.length-1]?.ts;
    const thrLine2=(y,col,lbl)=>({label:lbl,data:tsF?[{x:tsF,y},{x:tsL,y}]:[],borderColor:col,borderWidth:1.5,borderDash:[8,4],pointRadius:0,fill:false});
    indoorCharts.co2=new Chart(document.getElementById('indCO2Chart').getContext('2d'),{
      type:'line', data:{datasets:[
        {label:'CO₂',data:inCO2H.map(d=>({x:d.ts,y:d.value})),
         segment:{borderColor:ctx=>ctx.p1?.parsed?.y<800?'#3fb950':ctx.p1?.parsed?.y<1400?'#d29922':'#f85149'},
         backgroundColor:'transparent',borderWidth:2,pointRadius:0,tension:0.3,fill:false},
        thrLine2(800,'#3fb95066','✅ Gut – Grenze (800 ppm)'),
        thrLine2(1000,'#d2992266','⚠️ Lüften (1000 ppm)'),
        thrLine2(1400,'#f8514966','❌ Schlechte Luft (1400 ppm)'),
      ]},
      options:{responsive:true,maintainAspectRatio:false,interaction:{mode:'index',intersect:false},
        scales:{
          x:{type:'time',time:{tooltipFormat:'dd.MM.yyyy HH:mm',displayFormats:{hour:'dd.MM HH:mm',day:'dd.MM.yy',month:'MMM yy'}},grid:{color:'#30363d'},ticks:{color:'#8b949e',maxTicksLimit:8}},
          y:{min:350,grid:{color:'#30363d'},ticks:{color:'#8b949e',callback:v=>v.toLocaleString('de-DE')+' ppm'}},
        },
        plugins:{
          legend:{labels:{color:'#e6edf3',boxWidth:12,padding:10}},
          tooltip:{backgroundColor:'#161b22',borderColor:'#30363d',borderWidth:1,titleColor:'#e6edf3',bodyColor:'#8b949e',
            callbacks:{label:ctx=>{if(ctx.datasetIndex!==0) return null; const v=ctx.parsed.y; return ` CO₂: ${v?.toLocaleString('de-DE')} ppm  ${v<800?'✅ Frisch':v<1000?'🟢 Gut':v<1400?'⚠️ Lüften':'❌ Schlecht'}`;}}},
          zoom:{zoom:{wheel:{enabled:true},pinch:{enabled:true},mode:'x'},pan:{enabled:true,mode:'x'}},
        },
      },
    });
  }

  /* Chart 3: Innen vs. Außen */
  if((inTempSen&&outTempSen)||(inHumSen&&outHumSen)){
    const card=document.createElement('div'); card.className='chart-card';
    card.innerHTML=`<div class="chart-header"><h2>🌤️ Innen vs. Außen – Temperatur &amp; relative Feuchte</h2><span class="unit-badge">°C / %</span></div>
      <div class="chart-wrap tall"><canvas id="indInOutChart"></canvas></div>
      <div class="chart-hint">Temperaturdifferenz Innen–Außen zeigt Heizaufwand und Wärmedämmung. Feuchteunterschied deutet auf Lüftungsverhalten hin. Doppelachse: °C links, % rechts.</div>`;
    container.appendChild(card);
    const ds3=[];
    if(inTempSen)  ds3.push({label:`T Innen (${indoorModule})`,  data:inTempH.map(d=>({x:d.ts,y:d.value})),yAxisID:'yTIO',borderColor:'#4dc9f6',backgroundColor:'transparent',borderWidth:2,pointRadius:0,tension:0.3});
    if(outTempSen) ds3.push({label:`T Außen (${outdoorModuleInd})`,data:outTempH.map(d=>({x:d.ts,y:d.value})),yAxisID:'yTIO',borderColor:'#f59e0b',backgroundColor:'transparent',borderWidth:1.5,pointRadius:0,tension:0.3,borderDash:[5,3]});
    if(inHumSen)   ds3.push({label:`RH Innen (${indoorModule})`, data:inHumH.map(d=>({x:d.ts,y:d.value})),yAxisID:'yRHIO',borderColor:'#3fb950',backgroundColor:'transparent',borderWidth:2,pointRadius:0,tension:0.3});
    if(outHumSen)  ds3.push({label:`RH Außen (${outdoorModuleInd})`,data:outHumH.map(d=>({x:d.ts,y:d.value})),yAxisID:'yRHIO',borderColor:'#8b949e',backgroundColor:'transparent',borderWidth:1.5,pointRadius:0,tension:0.3,borderDash:[5,3]});
    indoorCharts.inout=new Chart(document.getElementById('indInOutChart').getContext('2d'),{
      type:'line', data:{datasets:ds3},
      options:{responsive:true,maintainAspectRatio:false,interaction:{mode:'index',intersect:false},
        scales:{
          x:{type:'time',time:{tooltipFormat:'dd.MM.yyyy HH:mm',displayFormats:{hour:'dd.MM HH:mm',day:'dd.MM.yy',month:'MMM yy'}},grid:{color:'#30363d'},ticks:{color:'#8b949e',maxTicksLimit:8}},
          yTIO:{type:'linear',position:'left',grid:{color:'#30363d'},ticks:{color:'#4dc9f6',callback:v=>v.toLocaleString('de-DE',{maximumFractionDigits:1})+'°C'},title:{display:true,text:'Temperatur °C',color:'#4dc9f6'}},
          yRHIO:{type:'linear',position:'right',min:0,max:100,grid:{display:false},ticks:{color:'#3fb950',callback:v=>v+'%'},title:{display:true,text:'Feuchte %',color:'#3fb950'}},
        },
        plugins:{legend:{labels:{color:'#e6edf3',boxWidth:12,padding:12}},
          tooltip:{backgroundColor:'#161b22',borderColor:'#30363d',borderWidth:1,titleColor:'#e6edf3',bodyColor:'#8b949e'},
          zoom:{zoom:{wheel:{enabled:true},pinch:{enabled:true},mode:'x'},pan:{enabled:true,mode:'x'}},
        },
      },
    });
  }

  /* Chart 4: Absolute Luftfeuchtigkeit */
  if(inTempSen&&inHumSen){
    const card=document.createElement('div'); card.className='chart-card';
    card.innerHTML=`<div class="chart-header"><h2>🌊 Absolute Luftfeuchtigkeit mit Komfortband (7–12 g/m³)</h2><span class="unit-badge">g/m³</span></div>
      <div class="chart-wrap tall"><canvas id="indAHChart"></canvas></div>
      <div class="chart-hint">Absolute Feuchte ist temperaturunabhängig und für Gesundheit/Komfort entscheidend. Ideal: 7–12 g/m³ (grünes Band). Unter 4 g/m³ → Schleimhäute trocken. Outdoor-Vergleich zeigt, ob Lüften hilft.</div>`;
    container.appendChild(card);
    const ahPts=derived.filter(d=>d.ah!==null).map(d=>({x:d.ts,y:d.ah}));
    const ahOutPts=derived.filter(d=>d.ahOut!==null).map(d=>({x:d.ts,y:d.ahOut}));
    const tsFA=ahPts[0]?.x, tsLA=ahPts[ahPts.length-1]?.x;
    const ds4=[
      {label:'AH Innen',data:ahPts,borderColor:'#3fb950',backgroundColor:'transparent',borderWidth:2,pointRadius:0,tension:0.3,fill:false,order:1},
      {label:'Komfortband oben (12)',data:tsFA?[{x:tsFA,y:12},{x:tsLA,y:12}]:[],borderColor:'#3fb95044',borderWidth:1,pointRadius:0,fill:'+1',backgroundColor:'#3fb95015',borderDash:[4,4],order:3},
      {label:'Komfortband unten (7)', data:tsFA?[{x:tsFA,y:7},{x:tsLA,y:7}]:[],borderColor:'#3fb95044',borderWidth:1,pointRadius:0,fill:false,backgroundColor:'transparent',borderDash:[4,4],order:4},
    ];
    if(ahOutPts.length) ds4.splice(1,0,{label:'AH Außen',data:ahOutPts,borderColor:'#f59e0b',backgroundColor:'transparent',borderWidth:1.5,pointRadius:0,tension:0.3,fill:false,order:2,borderDash:[5,3]});
    indoorCharts.ah=new Chart(document.getElementById('indAHChart').getContext('2d'),{
      type:'line', data:{datasets:ds4},
      options:{...commonChartOpts('g/m³',true),
        plugins:{...commonChartOpts('g/m³',true).plugins,
          legend:{labels:{color:'#e6edf3',boxWidth:12,padding:10,filter:it=>!it.text.includes('Komfortband')}},
        },
      },
    });
  }

  /* Chart 5: Wohlfühl-Score täglich */
  if(derived.some(d=>d.cs!==null)){
    const card=document.createElement('div'); card.className='chart-card';
    card.innerHTML=`<div class="chart-header"><h2>🏠 Täglicher Wohlfühl-Score</h2><span class="unit-badge">0–100</span></div>
      <div class="chart-wrap tall"><canvas id="indScoreChart"></canvas></div>
      <div class="chart-hint">Zusammengesetzt: Temperatur 30 % (18–24°C optimal) + Feuchte 30 % (40–60% optimal) + CO₂ 40 % (&lt;1000 ppm optimal). Grün ≥70, Gelb ≥40, Rot &lt;40.</div>`;
    container.appendChild(card);
    const dayMap5={};
    derived.forEach(d=>{
      if(d.cs===null) return;
      const dt=new Date(d.ts);
      const k=`${dt.getFullYear()}-${dt.getMonth()}-${dt.getDate()}`;
      if(!dayMap5[k]) dayMap5[k]={ts:new Date(dt.getFullYear(),dt.getMonth(),dt.getDate()).getTime(),vals:[]};
      dayMap5[k].vals.push(d.cs);
    });
    const spts=Object.values(dayMap5).sort((a,b)=>a.ts-b.ts).map(d=>({x:d.ts,y:Math.round(d.vals.reduce((a,b)=>a+b,0)/d.vals.length)}));
    const scol=spts.map(d=>d.y>=70?'#3fb950':d.y>=40?'#d29922':'#f85149');
    indoorCharts.score=new Chart(document.getElementById('indScoreChart').getContext('2d'),{
      type:'bar', data:{datasets:[{label:'Wohlfühl-Score',data:spts,backgroundColor:scol,borderColor:scol,borderWidth:0,borderRadius:3}]},
      options:{responsive:true,maintainAspectRatio:false,
        scales:{
          x:{type:'time',time:{tooltipFormat:'dd.MM.yyyy',displayFormats:{day:'dd.MM',month:'MMM yy'}},grid:{color:'#30363d'},ticks:{color:'#8b949e',maxTicksLimit:10}},
          y:{min:0,max:100,grid:{color:'#30363d'},ticks:{color:'#8b949e',callback:v=>v+'/100'},title:{display:true,text:'Komfort-Score',color:'#8b949e'}},
        },
        plugins:{legend:{display:false},tooltip:{backgroundColor:'#161b22',borderColor:'#30363d',borderWidth:1,titleColor:'#e6edf3',bodyColor:'#8b949e',
          callbacks:{label:ctx=>` Score: ${ctx.parsed.y}/100 — ${ctx.parsed.y>=70?'Behaglich':ctx.parsed.y>=40?'Mäßig':'Unbehaglich'}`}}},
      },
    });
  }

  /* Chart 6: Tages-Profil 24h */
  if((inTempSen||inHumSen||inCO2Sen)&&derived.length){
    const card=document.createElement('div'); card.className='chart-card';
    card.innerHTML=`<div class="chart-header"><h2>🕐 Typisches Tages-Profil (Ø je Stunde, alle Tage)</h2><span class="unit-badge">24h</span></div>
      <div class="chart-wrap tall"><canvas id="indHourChart"></canvas></div>
      <div class="chart-hint">Durchschnittlicher Tagesverlauf über alle Tage im Zeitraum. CO₂-Anstieg = Raumnutzung. Temperatur-Morgenanstieg = Heizsystem. Feuchte-Abfall = Lüftungsverhalten.</div>`;
    container.appendChild(card);
    const hB={t:Array.from({length:24},()=>[]),rh:Array.from({length:24},()=>[]),co2:Array.from({length:24},()=>[])};
    derived.forEach(d=>{const h=new Date(d.ts).getHours(); if(d.t!==null)hB.t[h].push(d.t); if(d.rh!==null)hB.rh[h].push(d.rh); if(d.co2!==null)hB.co2[h].push(d.co2);});
    const mn24=arr=>arr.map(vs=>vs.length?Math.round(vs.reduce((a,b)=>a+b,0)/vs.length*10)/10:null);
    const lbH=Array.from({length:24},(_,i)=>i.toString().padStart(2,'0')+':00');
    const ds6=[]; const scH6={x:{grid:{color:'#30363d'},ticks:{color:'#8b949e'}}};
    if(inTempSen){ds6.push({label:'Temperatur (°C)',data:mn24(hB.t),borderColor:'#4dc9f6',borderWidth:2.5,pointRadius:3,tension:0.4,fill:false,yAxisID:'yT6'}); scH6.yT6={type:'linear',position:'left',grid:{color:'#30363d44'},ticks:{color:'#4dc9f6',callback:v=>v+'°C'},title:{display:true,text:'°C',color:'#4dc9f6'}};}
    if(inHumSen) {ds6.push({label:'Feuchte (%)',   data:mn24(hB.rh),borderColor:'#3fb950',borderWidth:2.5,pointRadius:3,tension:0.4,fill:false,yAxisID:'yRH6'}); scH6.yRH6={type:'linear',position:'right',min:0,max:100,grid:{display:false},ticks:{color:'#3fb950',callback:v=>v+'%'},title:{display:true,text:'%',color:'#3fb950'}};}
    if(inCO2Sen) {ds6.push({label:'CO₂ (ppm)',    data:mn24(hB.co2),borderColor:'#bc8cff',borderWidth:2.5,pointRadius:3,tension:0.4,fill:false,yAxisID:'yCO26'}); scH6.yCO26={type:'linear',position:'right',grid:{display:false},ticks:{color:'#bc8cff',callback:v=>v.toLocaleString('de-DE')+' ppm'},title:{display:true,text:'CO₂ ppm',color:'#bc8cff'},...(inHumSen?{display:false}:{})};}
    indoorCharts.hour=new Chart(document.getElementById('indHourChart').getContext('2d'),{
      type:'line', data:{labels:lbH,datasets:ds6},
      options:{responsive:true,maintainAspectRatio:false,interaction:{mode:'index',intersect:false},scales:scH6,
        plugins:{legend:{labels:{color:'#e6edf3',boxWidth:12,padding:12}},tooltip:{backgroundColor:'#161b22',borderColor:'#30363d',borderWidth:1,titleColor:'#e6edf3',bodyColor:'#8b949e'}},
      },
    });
  }

  /* Chart 7: Komfort-Heatmap Wochentag × Stunde */
  if(derived.some(d=>d.cs!==null)){
    const card=document.createElement('div'); card.className='chart-card';
    card.innerHTML=`<div class="chart-header"><h2>📅 Komfort-Muster: Wochentag × Uhrzeit</h2><span class="unit-badge">Ø Score</span></div>
      <div id="indComfortHM" style="overflow-x:auto;margin-top:10px;"></div>
      <div class="chart-hint">Ø Wohlfühl-Score je Wochentag und Stunde. Grün = ideal, Gelb = mäßig, Rot = unbehaglich. Zeigt typische Schlaf-, Arbeits- und Freizeitmuster.</div>`;
    container.appendChild(card);
    const grid7=Array.from({length:7},()=>Array.from({length:24},()=>[]));
    derived.forEach(d=>{if(d.cs===null) return; const dt=new Date(d.ts); grid7[(dt.getDay()+6)%7][dt.getHours()].push(d.cs);});
    const mn7=grid7.map(r=>r.map(vs=>vs.length?Math.round(vs.reduce((a,b)=>a+b,0)/vs.length):null));
    const dow7=['Mo','Di','Mi','Do','Fr','Sa','So'];
    const hrs7=Array.from({length:24},(_,i)=>i.toString().padStart(2,'0'));
    const sCol7=s=>s===null?'#1a1f27':s>=70?`rgba(63,185,80,${0.35+s/200})`:(s>=40?`rgba(210,153,34,${0.35+s/200})`:`rgba(248,81,73,${0.35+s/200})`);
    let tbl7=`<table class="heatmap" style="min-width:640px"><tr><th></th>${hrs7.map(h=>`<th style="min-width:25px;font-size:10px;">${h}</th>`).join('')}</tr>`;
    dow7.forEach((d,di)=>{
      tbl7+=`<tr><th style="text-align:right;padding-right:6px;color:var(--muted);white-space:nowrap">${d}</th>`;
      hrs7.forEach((_,hi)=>{const v=mn7[di][hi]; tbl7+=`<td class="cell" style="background:${sCol7(v)};min-width:25px;" title="${d} ${hi}:00 – ${v!==null?v+'/100':'–'}">${v!==null?v:''}</td>`;});
      tbl7+='</tr>';
    });
    tbl7+='</table>';
    document.getElementById('indComfortHM').innerHTML=tbl7;
    const legDiv7=document.createElement('div'); legDiv7.className='heatmap-legend';
    legDiv7.innerHTML=`<span>Unbehaglich</span><div style="width:180px;height:10px;border-radius:3px;background:linear-gradient(to right,#f85149,#d29922,#3fb950)"></div><span>Ideal</span>`;
    card.appendChild(legDiv7);
  }

  /* Chart 8: Gefühlte Temperatur (Heat Index) */
  if(inTempSen&&inHumSen&&derived.some(d=>d.hi!==null&&d.t!==null&&Math.abs(d.hi-d.t)>0.3)){
    const card=document.createElement('div'); card.className='chart-card';
    card.innerHTML=`<div class="chart-header"><h2>🌡️ Gefühlte Temperatur (Heat Index) vs. gemessene Temperatur</h2><span class="unit-badge">°C</span></div>
      <div class="chart-wrap"><canvas id="indHIChart"></canvas></div>
      <div class="chart-hint">Heat Index (Rothfusz-Formel) berücksichtigt Luftfeuchtigkeit bei der Wärmewahrnehmung. Relevant ab ~26°C und &gt;40% relativer Feuchte.</div>`;
    container.appendChild(card);
    indoorCharts.hi=new Chart(document.getElementById('indHIChart').getContext('2d'),{
      type:'line', data:{datasets:[
        {label:'Gefühlte Temp. (Heat Index)',data:derived.filter(d=>d.hi!==null).map(d=>({x:d.ts,y:d.hi})),borderColor:'#f85149',backgroundColor:'#f8514912',borderWidth:2,pointRadius:0,tension:0.3,fill:false},
        {label:'Gemessene Temperatur',data:derived.filter(d=>d.t!==null).map(d=>({x:d.ts,y:d.t})),borderColor:'#4dc9f6',backgroundColor:'transparent',borderWidth:1.5,pointRadius:0,tension:0.3,fill:false,borderDash:[5,3]},
      ]},
      options:commonChartOpts('°C',true),
    });
  }
}

/* ── Apply ── */
function renderCurrentView() {
  if (currentView === 'charts')    renderCharts(lastFiltered);
  else if (currentView === 'records')  renderRecords(lastFilteredRaw);
  else if (currentView === 'trends')   renderTrends(lastFilteredRaw);
  else if (currentView === 'longterm') renderLongterm(lastFilteredRaw);
  else if (currentView === 'compare')  renderCompare(lastFilteredRaw);
  else if (currentView === 'climate')  renderClimate(lastFilteredRaw);
  else if (currentView === 'extremes') renderExtremes(lastFilteredRaw);
  else if (currentView === 'indoor')   renderIndoor(lastFilteredRaw);
}

/* Markiert den Zeitraum-Button, der zu Von/Bis passt (Alles, 7T … 5J), sonst keinen. */
function updatePresetHighlight() {
  const row = document.getElementById('presetRow');
  if (!row) return;
  const from = document.getElementById('dateFrom').value;
  const to   = document.getElementById('dateTo').value;
  const bounds = getDateBounds();
  let active = null;
  if (from === bounds.min && to === bounds.max) {
    active = '0';
  } else if (to === bounds.max && from) {
    const maxMs = new Date(bounds.max).getTime();
    for (const days of [7, 30, 90, 365, 1825]) {
      const iso = new Date(maxMs - days * 86400000).toISOString().slice(0, 10);
      if (from === (iso < bounds.min ? bounds.min : iso)) { active = String(days); break; }
    }
  }
  row.querySelectorAll('.preset-btn').forEach(b =>
    b.classList.toggle('active-range', b.dataset.days === active));
}

/* Getippte Daten sofort übernehmen, sobald ein vollständiges, plausibles Datum da ist. */
function onDateInputChange() {
  const ok = id => /^\d{4}-\d{2}-\d{2}$/.test(document.getElementById(id).value)
    && +document.getElementById(id).value.slice(0, 4) >= 1990;
  if (ok('dateFrom') && ok('dateTo')) applyFilters();
}

function applyFilters(options = {}) {
  const from = document.getElementById('dateFrom').value;
  const to   = document.getElementById('dateTo').value;
  const tsFrom = from ? new Date(from).getTime() : 0;
  const tsTo   = to   ? new Date(to).getTime() + 86399999 : Infinity;

  const rawFiltered = FLAT.filter(d =>
    d.ts >= tsFrom && d.ts <= tsTo &&
    selModules.has(d.module) &&
    selSensors.has(d.sensor)
  );

  lastFilteredRaw = rawFiltered;
  lastFiltered = aggregateData(rawFiltered, aggMode);
  updatePresetHighlight();
  if (!options.deferRender) renderCurrentView();

  document.getElementById('fileInfo').textContent =
    `${lastFiltered.length.toLocaleString('de-DE')} Punkte (${aggMode}) · ${rawFiltered.length.toLocaleString('de-DE')} Roh · ${from} bis ${to}`;
}

function resetFilters() {
  const bounds = getDateBounds();
  document.getElementById('dateFrom').value = bounds.min;
  document.getElementById('dateTo').value   = bounds.max;
  applyDefaultSelection();
  buildChips('moduleChips', PAYLOAD.modules, selModules);
  buildChips('sensorChips', PAYLOAD.sensors, selSensors);
  applyFilters();
}

/* ── Init ── */
window.addEventListener('load', () => {
  document.getElementById('liveInterval').value = '15';
  try { applyLiveSelectionState(localStorage.getItem(LIVE_SELECTION_KEY) === '1'); }
  catch (error) { applyLiveSelectionState(false); }
  buildLiveSelectors();
  renderLiveCarousel();
  restoreLiveResume();
  pollLiveFeed();
  setInterval(pollLiveFeed, LIVE_POLL_MS);
  if (window.location.protocol === 'http:' || window.location.protocol === 'https:') {
    setInterval(checkForUpdatedData, LIVE_DATA_CHECK_INTERVAL_MS);
  } else {
    document.getElementById('liveDataStatus').textContent =
      'Automatische Datenprüfung nur auf der veröffentlichten Website.';
  }
  const bounds = getDateBounds();
  document.getElementById('dateFrom').value = bounds.min;
  document.getElementById('dateTo').value   = bounds.max;
  document.getElementById('dateFrom').addEventListener('change', onDateInputChange);
  document.getElementById('dateTo').addEventListener('change', onDateInputChange);
  applyDefaultSelection();
  buildChips('moduleChips', PAYLOAD.modules, selModules);
  buildChips('sensorChips', PAYLOAD.sensors, selSensors);
  if (PAYLOAD.locked_enc) {
    document.getElementById('indoorLockPanel').style.display = 'block';
  }
  document.getElementById('fileInfo').textContent =
    `${FLAT.length.toLocaleString('de-DE')} Datenpunkte geladen · ${bounds.min} bis ${bounds.max}`;
  applyFilters({ deferRender: true });
  requestAnimationFrame(() => {
    requestAnimationFrame(() => renderCurrentView());
  });
});
</script>
</body>
</html>
"""


def generate_html(payload: dict) -> str:
    json_str = json.dumps(payload, ensure_ascii=False, separators=(',', ':'))
    version = hashlib.sha256(json_str.encode('utf-8')).hexdigest()
    return (HTML_TEMPLATE.replace('__DATA_VERSION__', version)
            .replace('__PAYLOAD__', json_str))


def open_in_browser(html: str, title: str = 'netatmo_viewer') -> str:
    fd, path = tempfile.mkstemp(suffix='.html', prefix=title + '_')
    with os.fdopen(fd, 'w', encoding='utf-8') as f:
        f.write(html)
    webbrowser.open(f'file:///{path.replace(os.sep, "/")}')
    return path


def default_pages_index_path() -> str:
    """Zielpfad für GitHub Pages: docs/index.html im Projektordner."""
    folder = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(folder, 'docs', 'index.html')


def export_html(html: str, path: str | None = None, *,
                payload: dict) -> str:
    """Schreibt die Viewer-HTML als veröffentlichbare statische App."""
    target = path or default_pages_index_path()
    os.makedirs(os.path.dirname(target), exist_ok=True)
    with open(target, 'w', encoding='utf-8') as f:
        f.write(html)

    json_str = json.dumps(payload, ensure_ascii=False, separators=(',', ':'))
    version_path = os.path.join(os.path.dirname(target), 'data-version.json')
    with open(version_path, 'w', encoding='utf-8') as f:
        json.dump({'version': hashlib.sha256(json_str.encode('utf-8')).hexdigest()},
                  f, separators=(',', ':'))

    nojekyll_path = os.path.join(os.path.dirname(target), '.nojekyll')
    with open(nojekyll_path, 'a', encoding='utf-8'):
        pass
    return target


# ─────────────────────────────────────────────
#  tkinter GUI
# ─────────────────────────────────────────────

class ViewerApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        root.title('Netatmo Daten-Viewer')
        root.geometry('900x650')
        root.minsize(600, 450)

        style = ttk.Style()
        style.theme_use('clam')

        self.filepath = tk.StringVar()
        self.status = tk.StringVar(value='Bereit.')
        self._live_interval = tk.StringVar(value='5')
        self._live_interval_note = tk.StringVar(
            value='Karussell wechselt alle 5 Sekunden.')
        self._live_interval_seconds = 5
        self._data = []
        self._source_files = []  # Liste der bereits eingelesenen Dateipfade
        self._direct_import_running = False
        self._live_page = 1
        self._live_animation_after = None
        self._live_timer_after = None
        self._live_animation_items = None
        self._live_animation_frame = 0
        self._live_animation_frames = 14
        self._fullscreen = False

        self._build_ui()
        root.bind('<Escape>', self._exit_fullscreen)
        self._schedule_live_advance()
        self._auto_load_cache()

    def _build_ui(self):
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        self.live_tab = ttk.Frame(self.notebook)
        self.data_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.live_tab, text='Live')
        self.notebook.add(self.data_tab, text='Daten')
        self.notebook.select(self.live_tab)
        self._build_live_tab()

        pad = {'padx': 16, 'pady': 8}

        # ── Datei ──
        file_frame = ttk.LabelFrame(
            self.data_tab, text='Excel / CSV Datei', padding=10)
        file_frame.pack(fill=tk.X, **pad)
        file_frame.columnconfigure(0, weight=1)
        ttk.Entry(file_frame, textvariable=self.filepath).grid(
            row=0, column=0, columnspan=3, sticky='ew')
        ttk.Button(file_frame, text='Durchsuchen…', command=self._browse).grid(
            row=0, column=3, padx=(6, 0))

        ttk.Button(file_frame, text='Laden (ersetzen)',
                   command=self._load_replace).grid(
            row=1, column=0, sticky='ew', pady=(8, 0))
        ttk.Button(file_frame, text='➕ Delta hinzufügen',
                   command=self._load_delta).grid(
            row=1, column=1, sticky='ew', padx=(6, 0), pady=(8, 0))
        ttk.Button(file_frame, text='🗑 Cache löschen',
                   command=self._clear_cache).grid(
            row=1, column=2, sticky='ew', padx=(6, 0), pady=(8, 0))
        btn_cache_to_sqlite = ttk.Button(
            file_frame, text='Cache in SQLite kopieren',
            command=self._copy_cache_to_archive)
        btn_cache_to_sqlite.grid(
            row=2, column=0, columnspan=2, sticky='ew', pady=(6, 0))
        btn_open_archive = ttk.Button(
            file_frame, text='SQLite-Archiv öffnen',
            command=self._open_archive)
        btn_open_archive.grid(
            row=2, column=2, sticky='ew', padx=(6, 0), pady=(6, 0))
        file_frame.columnconfigure(0, weight=1)
        file_frame.columnconfigure(1, weight=1)
        file_frame.columnconfigure(2, weight=1)

        # ── Direktimport ──
        direct_frame = ttk.LabelFrame(
            self.data_tab, text='Direkt von Netatmo', padding=10)
        direct_frame.pack(fill=tk.X, **pad)
        direct_frame.columnconfigure(0, weight=1)
        ttk.Label(
            direct_frame,
            text='Lädt ohne Excel-Zwischenschritt und fügt neue Punkte dem Buffer hinzu.',
            foreground='gray').grid(row=0, column=0, sticky='w')
        self.btn_direct = ttk.Button(
            direct_frame, text='Netatmo direkt laden (Delta)',
            command=self._start_direct_import)
        self.btn_direct.grid(row=1, column=0, sticky='ew', pady=(8, 0))
        self._autopush_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            direct_frame,
            text='Nach Import automatisch → GitHub Pages aktualisieren (git push)',
            variable=self._autopush_var).grid(row=2, column=0, sticky='w', pady=(6, 0))

        # ── Info ──
        info_frame = ttk.LabelFrame(
            self.data_tab, text='Geladene Daten', padding=10)
        info_frame.pack(fill=tk.X, **pad)
        self.info_text = tk.Text(info_frame, height=8, state=tk.DISABLED,
                                 background='#f5f5f5', relief='flat', wrap=tk.WORD)
        self.info_text.pack(fill=tk.X)

        # ── Öffnen ──
        action_frame = ttk.Frame(self.data_tab)
        action_frame.pack(pady=(0, 8))
        self.btn_open = ttk.Button(
            action_frame, text='Im Browser öffnen  ➜', command=self._open,
            state=tk.DISABLED)
        self.btn_open.pack(side=tk.LEFT, padx=(0, 8))
        self.btn_open_docs = ttk.Button(
            action_frame, text='Im Browser (GitHub snapshot)',
            command=self._open_docs_snapshot, state=tk.NORMAL)
        self.btn_open_docs.pack(side=tk.LEFT, padx=(8, 0))
        self.btn_export_pages = ttk.Button(
            action_frame, text='Für GitHub Pages exportieren',
            command=self._export_for_github_pages, state=tk.DISABLED)
        self.btn_export_pages.pack(side=tk.LEFT)

        # ── Status ──
        ttk.Label(self.data_tab, textvariable=self.status, foreground='gray',
                  font=('Segoe UI', 9)).pack()

    def _build_live_tab(self):
        controls = ttk.Frame(self.live_tab, padding=(12, 10))
        controls.pack(fill=tk.X)

        ttk.Label(controls, text='Intervall (Sek.):').pack(
            side=tk.LEFT, padx=(0, 6))
        interval = ttk.Spinbox(
            controls, from_=1, to=3600, increment=1, width=6,
            textvariable=self._live_interval)
        interval.pack(side=tk.LEFT)
        interval.bind('<Return>', self._apply_live_interval)
        interval.bind('<FocusOut>', self._apply_live_interval)
        ttk.Button(
            controls, text='Übernehmen',
            command=self._apply_live_interval).pack(side=tk.LEFT, padx=6)
        ttk.Label(
            controls, textvariable=self._live_interval_note,
            foreground='gray').pack(side=tk.LEFT, padx=8)
        self._fullscreen_button = ttk.Button(
            controls, text='Vollbild', command=self._toggle_fullscreen)
        self._fullscreen_button.pack(side=tk.RIGHT)

        self.live_canvas = tk.Canvas(
            self.live_tab, background='#111827', highlightthickness=0)
        self.live_canvas.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 12))
        self._live_current_item = self.live_canvas.create_text(
            0, 0, text='1', fill='white',
            font=('Segoe UI', 144, 'bold'))
        self.live_canvas.bind('<Configure>', self._center_live_page)
        self.root.after_idle(self._center_live_page)

    def _center_live_page(self, _event=None):
        if self._live_animation_items is None:
            self.live_canvas.coords(
                self._live_current_item,
                self.live_canvas.winfo_width() / 2,
                self.live_canvas.winfo_height() / 2)

    def _schedule_live_advance(self):
        if self._live_timer_after is not None:
            self.root.after_cancel(self._live_timer_after)
        self._live_timer_after = self.root.after(
            self._live_interval_seconds * 1000,
            self._advance_live_page)

    def _advance_live_page(self):
        self._live_timer_after = None
        if self._live_animation_items is not None:
            self._schedule_live_advance()
            return

        next_page = self._live_page % 4 + 1
        width = self.live_canvas.winfo_width()
        center_x = width / 2
        center_y = self.live_canvas.winfo_height() / 2
        incoming = self.live_canvas.create_text(
            center_x + width, center_y, text=str(next_page), fill='white',
            font=('Segoe UI', 144, 'bold'))
        self._live_animation_items = (self._live_current_item, incoming)
        self._live_animation_frame = 0
        self._animate_live_page()
        self._schedule_live_advance()

    def _animate_live_page(self):
        frame = self._live_animation_frame
        progress = frame / self._live_animation_frames
        center_x = self.live_canvas.winfo_width() / 2
        center_y = self.live_canvas.winfo_height() / 2
        width = self.live_canvas.winfo_width()
        outgoing, incoming = self._live_animation_items
        self.live_canvas.coords(
            outgoing, center_x - width * progress, center_y)
        self.live_canvas.coords(
            incoming, center_x + width * (1 - progress), center_y)

        if frame >= self._live_animation_frames:
            self.live_canvas.delete(outgoing)
            self._live_current_item = incoming
            self._live_page = self._live_page % 4 + 1
            self._live_animation_items = None
            self._live_animation_after = None
            return

        self._live_animation_frame += 1
        self._live_animation_after = self.root.after(
            25, self._animate_live_page)

    def _apply_live_interval(self, _event=None):
        try:
            seconds = int(self._live_interval.get())
        except ValueError:
            messagebox.showwarning(
                'Ungültiges Intervall',
                'Bitte eine ganze Zahl zwischen 1 und 3600 eingeben.')
            self._live_interval.set(str(self._live_interval_seconds))
            return 'break'

        if not 1 <= seconds <= 3600:
            messagebox.showwarning(
                'Ungültiges Intervall',
                'Das Intervall muss zwischen 1 und 3600 Sekunden liegen.')
            self._live_interval.set(str(self._live_interval_seconds))
            return 'break'

        self._live_interval_seconds = seconds
        self._live_interval.set(str(seconds))
        self._live_interval_note.set(
            f'Karussell wechselt alle {seconds} Sekunden.')
        self._schedule_live_advance()
        return 'break'

    def _toggle_fullscreen(self):
        self._fullscreen = not self._fullscreen
        self.root.attributes('-fullscreen', self._fullscreen)
        self._fullscreen_button.config(
            text='Vollbild beenden' if self._fullscreen else 'Vollbild')

    def _exit_fullscreen(self, _event=None):
        if self._fullscreen:
            self._fullscreen = False
            self.root.attributes('-fullscreen', False)
            self._fullscreen_button.config(text='Vollbild')

    # ── Persistenz ──
    def _auto_load_cache(self):
        data, meta = load_cache()
        if data:
            self._data = data
            self._source_files = (meta or {}).get(
                'sources', []) if meta else []
            saved_at = (meta or {}).get('saved_at', '?') if meta else '?'
            self._refresh_info(
                cache_note=f'aus Cache (gespeichert: {saved_at})')
            self.btn_open.config(state=tk.NORMAL)
            self.btn_export_pages.config(state=tk.NORMAL)
            self.status.set(
                f'{len(self._data):,} Punkte aus Cache geladen.')
            return

        data, meta = load_archive()
        if data:
            self._data = data
            self._source_files = (meta or {}).get(
                'sources', []) if meta else []
            self._refresh_info(cache_note='aus SQLite-Archiv')
            self.btn_open.config(state=tk.NORMAL)
            self.btn_export_pages.config(state=tk.NORMAL)
            self._save_to_cache()
            self.status.set(
                f'{len(self._data):,} Punkte aus SQLite-Archiv geladen.')
            return

        self.status.set(
            'Kein Cache/Archiv gefunden – bitte eine Datei laden.')

    def _save_to_cache(self):
        meta = {
            'saved_at': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'sources': self._source_files,
            'count':   len(self._data),
        }
        try:
            save_cache(self._data, meta)
        except OSError as e:
            messagebox.showwarning(
                'Cache nicht gespeichert', f'Konnte Cache nicht schreiben:\n{e}')

    def _save_to_archive(self, data: list, source: str = '') -> tuple:
        try:
            return save_archive(data, source)
        except (OSError, sqlite3.Error, ValueError, TypeError, KeyError) as e:
            messagebox.showwarning(
                'Archiv nicht gespeichert',
                f'Konnte SQLite-Archiv nicht schreiben:\n{e}')
            return archive_path(), 0, len(data)

    def _copy_cache_to_archive(self):
        data, meta = load_cache()
        if not data:
            messagebox.showinfo(
                'Cache kopieren',
                f'Kein Cache gefunden:\n{cache_path()}')
            return

        sources = (meta or {}).get('sources', []) if meta else []
        source_label = 'Cache-Migration aus cache.pkl.gz'
        if sources:
            shown = ', '.join(os.path.basename(p) for p in sources[:5])
            if len(sources) > 5:
                shown += f' (+{len(sources) - 5} weitere)'
            source_label = f'Cache-Migration: {shown}'

        archive_file, added, dupes = self._save_to_archive(data, source_label)
        self._data = data
        self._source_files = sources
        self._refresh_info(
            cache_note=f'Cache → SQLite: +{added:,} neu / {dupes:,} bekannt')
        self.btn_open.config(state=tk.NORMAL)
        self.btn_export_pages.config(state=tk.NORMAL)
        self.status.set(
            f'Cache in SQLite kopiert: +{added:,} neu / {dupes:,} bekannt.')
        messagebox.showinfo(
            'Cache kopiert',
            f'{len(data):,} Cache-Punkte verarbeitet.\n'
            f'Neu im Archiv: {added:,}\n'
            f'Bereits vorhanden: {dupes:,}\n\n'
            f'{archive_file}')

    def _clear_cache(self):
        if not messagebox.askyesno(
                'Cache löschen',
                'Cache-Datei wirklich löschen? '
                'Die aktuell geladenen Daten bleiben im Speicher.'):
            return
        if clear_cache():
            self.status.set('Cache gelöscht.')
        else:
            self.status.set('Kein Cache vorhanden.')

    def _open_archive(self):
        path = archive_path()
        if not os.path.isfile(path):
            data, _meta = load_cache()
            if data and messagebox.askyesno(
                    'SQLite-Archiv',
                    'Noch keine Archivdatei vorhanden. Soll der vorhandene '
                    f'Cache jetzt nach SQLite kopiert werden?\n\n{path}'):
                self._copy_cache_to_archive()
            else:
                messagebox.showinfo(
                    'SQLite-Archiv',
                    'Noch keine Archivdatei vorhanden. Sie wird beim nächsten '
                    f'Import angelegt:\n{path}')
                return
            if not os.path.isfile(path):
                return
        try:
            os.startfile(path)
        except OSError as e:
            messagebox.showerror(
                'SQLite-Archiv öffnen',
                'Konnte die Archivdatei nicht öffnen. Installieren Sie z.B. '
                'DB Browser for SQLite oder öffnen Sie die Datei manuell:\n'
                f'{path}\n\n{e}')

    # ── Datei-Handling ──
    def _browse(self):
        filetypes = [('Excel / CSV', '*.xlsx *.xls *.csv'),
                     ('Alle Dateien', '*.*')]
        path = filedialog.askopenfilename(filetypes=filetypes)
        if path:
            self.filepath.set(path)

    def _read_file_or_warn(self, path: str):
        if not path or not os.path.isfile(path):
            messagebox.showerror(
                'Fehler', 'Bitte eine gültige Datei auswählen.')
            return None
        self.status.set('Lese Datei…')
        self.root.update()
        try:
            return load_data(path)
        except (ValueError, ImportError, OSError, KeyError) as e:
            messagebox.showerror('Fehler beim Laden', str(e))
            self.status.set('Fehler beim Laden.')
            return None

    def _load_replace(self):
        path = self.filepath.get().strip()
        new_data = self._read_file_or_warn(path)
        if new_data is None:
            return
        self._data = new_data
        self._source_files = [path]
        archive_file, arch_added, arch_dupes = self._save_to_archive(
            new_data, path)
        self._refresh_info(cache_note='neu eingelesen')
        self.btn_open.config(state=tk.NORMAL)
        self.btn_export_pages.config(state=tk.NORMAL)
        self._save_to_cache()
        self.status.set(
            f'{len(self._data):,} Punkte geladen. '
            f'Archiv: +{arch_added:,} neu / {arch_dupes:,} bekannt '
            f'({os.path.basename(archive_file)}).')

    def _load_delta(self):
        path = self.filepath.get().strip()
        new_data = self._read_file_or_warn(path)
        if new_data is None:
            return
        before = len(self._data)
        self._data, added, dupes = merge_data(self._data, new_data)
        if path not in self._source_files:
            self._source_files.append(path)
        archive_file, arch_added, arch_dupes = self._save_to_archive(
            new_data, path)
        self._refresh_info(
            cache_note=f'Δ: +{added:,} neu / {dupes:,} Duplikate ignoriert')
        self.btn_open.config(state=tk.NORMAL)
        self.btn_export_pages.config(state=tk.NORMAL)
        self._save_to_cache()
        self.status.set(
            f'Delta-Import: {before:,} → {len(self._data):,} '
            f'(+{added:,} neu, {dupes:,} Duplikate übersprungen). '
            f'Archiv: +{arch_added:,} neu / {arch_dupes:,} bekannt '
            f'({os.path.basename(archive_file)}).')

    def _default_direct_start_date(self) -> datetime.datetime:
        if not self._data:
            return datetime.datetime(datetime.datetime.now().year, 1, 1)
        last_ts = max(d['ts'] for d in self._data)
        last_dt = datetime.datetime.fromtimestamp(last_ts / 1000)
        return datetime.datetime.combine(last_dt.date(), datetime.time())

    def _start_direct_import(self):
        if self._direct_import_running:
            return
        try:
            from netatmo import LoginWindow
        except ImportError as e:
            messagebox.showerror(
                'Netatmo Direktimport',
                f'netatmo.py konnte nicht geladen werden:\n{e}')
            return

        login_win = tk.Toplevel(self.root)
        login_win.transient(self.root)
        login_win.grab_set()

        def on_success(creds):
            login_win.grab_release()
            login_win.destroy()
            self._ask_direct_import_range(creds)

        LoginWindow(login_win, on_success=on_success)

    def _ask_direct_import_range(self, creds: dict):
        dialog = tk.Toplevel(self.root)
        dialog.title('Netatmo Direktimport')
        dialog.geometry('360x190')
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        frame = ttk.Frame(dialog, padding=16)
        frame.pack(fill=tk.BOTH, expand=True)
        frame.columnconfigure(1, weight=1)

        default_start = self._default_direct_start_date().strftime('%Y-%m-%d')
        default_end = datetime.datetime.now().strftime('%Y-%m-%d')
        start_var = tk.StringVar(value=default_start)
        end_var = tk.StringVar(value=default_end)

        ttk.Label(frame, text='Startdatum (JJJJ-MM-TT):').grid(
            row=0, column=0, sticky='w', pady=5, padx=(0, 8))
        ttk.Entry(frame, textvariable=start_var).grid(
            row=0, column=1, sticky='ew', pady=5)
        ttk.Label(frame, text='Enddatum (JJJJ-MM-TT):').grid(
            row=1, column=0, sticky='w', pady=5, padx=(0, 8))
        ttk.Entry(frame, textvariable=end_var).grid(
            row=1, column=1, sticky='ew', pady=5)
        ttk.Label(
            frame,
            text='Es werden alle verfügbaren Module und Sensoren geladen.',
            foreground='gray', wraplength=320).grid(
            row=2, column=0, columnspan=2, sticky='w', pady=(4, 10))

        btns = ttk.Frame(frame)
        btns.grid(row=3, column=0, columnspan=2, sticky='e')

        def cancel():
            dialog.grab_release()
            dialog.destroy()

        def start():
            try:
                start_date = datetime.datetime.strptime(
                    start_var.get().strip(), '%Y-%m-%d')
                end_date = datetime.datetime.strptime(
                    end_var.get().strip(), '%Y-%m-%d')
            except ValueError:
                messagebox.showerror(
                    'Netatmo Direktimport', 'Ungültiges Datumsformat.')
                return
            if end_date <= start_date:
                messagebox.showerror(
                    'Netatmo Direktimport', 'Enddatum muss nach dem Startdatum liegen.')
                return
            # Enddatum ist einschließlich: bis Ende des gewählten Tages laden,
            # nicht nur bis Mitternacht am Tagesbeginn (sonst fehlen heutige Daten).
            end_date_inclusive = min(
                end_date + datetime.timedelta(days=1),
                datetime.datetime.now())
            dialog.grab_release()
            dialog.destroy()
            self._run_direct_import(creds, start_date, end_date_inclusive)

        ttk.Button(btns, text='Abbrechen', command=cancel).pack(
            side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text='Laden', command=start).pack(side=tk.RIGHT)

    def _run_direct_import(self, creds: dict, start_date: datetime.datetime,
                           end_date: datetime.datetime):
        self._direct_import_running = True
        self.btn_direct.config(state=tk.DISABLED)
        self.status.set('Netatmo Direktimport startet…')

        thread = threading.Thread(
            target=self._direct_import_worker,
            args=(creds, start_date, end_date),
            daemon=True)
        thread.start()

    def _direct_import_worker(self, creds: dict, start_date: datetime.datetime,
                              end_date: datetime.datetime):
        try:
            from netatmo import NetatmoDataDownloader

            downloader = NetatmoDataDownloader(
                creds['client_id'], creds['client_secret'], creds['access_token'])
            stations_data = downloader.get_stations_data()
            if not stations_data:
                self.root.after(0, lambda: self._finish_direct_import(
                    None, 'Konnte Stationsdaten nicht laden.'))
                return

            devices = stations_data.get('body', {}).get('devices', [])
            if not devices:
                self.root.after(0, lambda: self._finish_direct_import(
                    None, 'Keine Netatmo-Geräte gefunden.'))
                return

            device_id = devices[0].get('_id')
            modules = downloader.extract_modules(devices)
            total_requests = sum(len(m.get('data_types', []))
                                 for m in modules.values())
            completed = 0
            rows = []

            for module_id, module_info in modules.items():
                module_name = module_info.get('name', module_id)
                for sensor_type in module_info.get('data_types', []):
                    completed += 1
                    self.root.after(0, lambda c=completed, t=total_requests,
                                    m=module_name, s=sensor_type:
                                    self.status.set(
                                        f'Lade Netatmo {c}/{t}: {m} / {s}…'))
                    rows.extend(downloader.get_sensor_data(
                        device_id, module_id, module_name, sensor_type,
                        start_date, end_date))

            data = self._convert_netatmo_rows(rows)
            self.root.after(0, lambda: self._finish_direct_import(
                data,
                f'Netatmo API {start_date:%Y-%m-%d} bis {end_date:%Y-%m-%d}'))
        except (AttributeError, ImportError, KeyError, OSError, RuntimeError, TypeError, ValueError) as e:
            self.root.after(0, lambda err=e: self._finish_direct_import(
                None, f'Unerwarteter Fehler: {err}'))

    def _convert_netatmo_rows(self, rows: list) -> list:
        result = []
        for row in rows:
            try:
                dt = row['Sortierung']
                value = float(row['Wert'])
                result.append({
                    'ts': int(dt.timestamp() * 1000),
                    'date': dt.date().isoformat(),
                    'module': str(row.get('Module', '') or '').strip(),
                    'sensor': str(row.get('Messwert', '') or '').strip(),
                    'value': value,
                    'unit': str(row.get('Einheit', '') or '').strip(),
                })
            except (ValueError, TypeError, KeyError, AttributeError):
                continue
        return result

    def _finish_direct_import(self, new_data, source_or_error: str):
        self._direct_import_running = False
        self.btn_direct.config(state=tk.NORMAL)
        if new_data is None:
            messagebox.showerror('Netatmo Direktimport', source_or_error)
            self.status.set('Netatmo Direktimport fehlgeschlagen.')
            return
        if not new_data:
            messagebox.showwarning(
                'Netatmo Direktimport', 'Keine Daten im gewählten Zeitraum gefunden.')
            self.status.set('Netatmo Direktimport ohne Daten beendet.')
            return

        before = len(self._data)
        self._data, added, dupes = merge_data(self._data, new_data)
        if source_or_error not in self._source_files:
            self._source_files.append(source_or_error)
        archive_file, arch_added, arch_dupes = self._save_to_archive(
            new_data, source_or_error)
        self._refresh_info(
            cache_note=f'Netatmo Δ: +{added:,} neu / {dupes:,} Duplikate ignoriert')
        self.btn_open.config(state=tk.NORMAL)
        self.btn_export_pages.config(state=tk.NORMAL)
        self._save_to_cache()
        self.status.set(
            f'Netatmo Direktimport: {before:,} → {len(self._data):,} '
            f'(+{added:,} neu, {dupes:,} Duplikate übersprungen). '
            f'Archiv: +{arch_added:,} neu / {arch_dupes:,} bekannt '
            f'({os.path.basename(archive_file)}).')
        if self._autopush_var.get():
            threading.Thread(
                target=self._auto_push_github,
                args=(list(self._data),),
                daemon=True).start()

    def _auto_push_github(self, data: list) -> None:
        import subprocess

        def _run(cmd, **kw):
            """Run git command, raise with stderr on failure."""
            r = subprocess.run(cmd, cwd=repo_root,
                               capture_output=True, text=True, **kw)
            if r.returncode != 0:
                detail = (r.stderr or r.stdout or '').strip()
                raise RuntimeError(f"{' '.join(cmd)}\n{detail}")
            return r

        repo_root = os.path.dirname(os.path.abspath(__file__))
        docs_dir = os.path.join(repo_root, 'docs')
        os.makedirs(docs_dir, exist_ok=True)

        self.root.after(0, lambda: self.status.set(
            'GitHub Pages: exportiere HTML + data.json…'))
        try:
            data_file = os.path.join(docs_dir, 'data.json')
            with open(data_file, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, separators=(',', ':'))

            payload = prepare_chart_payload(data)
            html = generate_html(payload)
            export_html(html, payload=payload)
            open(os.path.join(docs_dir, '.nojekyll'), 'a').close()

            # Ermittle den aktuellen Branch (funktioniert mit main, master, gh-pages)
            branch = _run(['git', 'branch', '--show-current']).stdout.strip()

            today = datetime.datetime.now().strftime('%Y-%m-%d %H:%M')
            self.root.after(0, lambda: self.status.set(
                f'GitHub Pages: git push → {branch}…'))

            # data.json nicht in git (zu groß); HTML, Versionsdatei und .nojekyll
            _run(['git', 'add', 'docs/index.html', 'docs/data-version.json',
                  'docs/.nojekyll'])
            diff = subprocess.run(
                ['git', 'diff', '--cached', '--quiet'], cwd=repo_root)
            if diff.returncode != 0:
                _run(['git', 'commit', '-m', f'auto: Netatmo Update {today}'])
                _run(['git', 'push', 'origin', branch])
                self.root.after(0, lambda t=today: self.status.set(
                    f'✅ GitHub Pages aktualisiert ({t}) – '
                    'live in ~1 Min.: https://falcon237.github.io/WeatherApp/'))
            else:
                self.root.after(0, lambda: self.status.set(
                    'GitHub Pages: keine Änderungen – kein Push nötig.'))
        except Exception as exc:
            err = str(exc)
            self.root.after(0, lambda e=err: self.status.set(
                f'❌ GitHub Push fehlgeschlagen: {e}'))

    def _refresh_info(self, cache_note: str = ''):
        if not self._data:
            text = 'Keine Daten geladen.'
        else:
            modules = sorted({d['module'] for d in self._data})
            sensors = sorted({d['sensor'] for d in self._data})
            dates = [d['date'] for d in self._data]
            min_d, max_d = min(dates), max(dates)
            sources = ('\nQuellen:      '
                       + '\n              '.join(
                           os.path.basename(p) for p in self._source_files)
                       ) if self._source_files else ''
            note = f'  [{cache_note}]' if cache_note else ''
            text = (
                f"Datenpunkte:  {len(self._data):,}{note}\n"
                f"Zeitraum:     {min_d}  →  {max_d}\n"
                f"Module ({len(modules)}):   {', '.join(modules)}\n"
                f"Sensoren ({len(sensors)}): {', '.join(sensors)}"
                f"\nArchiv:      {archive_path()}"
                f"{sources}"
            )
        self.info_text.config(state=tk.NORMAL)
        self.info_text.delete('1.0', tk.END)
        self.info_text.insert(tk.END, text)
        self.info_text.config(state=tk.DISABLED)

    def _open(self):
        if not self._data:
            messagebox.showwarning(
                'Keine Daten', 'Bitte zuerst eine Datei laden.')
            return
        self.status.set('Erstelle HTML…')
        self.root.update()
        try:
            payload = prepare_chart_payload(self._data)
            html = generate_html(payload)
            path = open_in_browser(html)
            self.status.set(
                f'Browser geöffnet. Temp-Datei: {os.path.basename(path)}')
        except (OSError, ValueError, KeyError) as e:
            messagebox.showerror('Fehler', str(e))
            self.status.set('Fehler beim Öffnen.')

    def _open_docs_snapshot(self):
        """Öffnet lokal vorhandenes docs/index.html (GitHub Pages Snapshot)."""
        repo_root = os.path.dirname(os.path.abspath(__file__))
        docs_index = os.path.join(repo_root, 'docs', 'index.html')
        if not os.path.isfile(docs_index):
            messagebox.showerror(
                'Nicht gefunden', f'Datei nicht gefunden:\n{docs_index}')
            return
        try:
            webbrowser.open(f'file:///{docs_index.replace(os.sep, "/")}')
            self.status.set(
                f'Browser geöffnet: {os.path.basename(docs_index)}')
        except OSError as e:
            messagebox.showerror('Fehler', str(e))
            self.status.set('Fehler beim Öffnen.')

    def _export_for_github_pages(self):
        if not self._data:
            messagebox.showwarning(
                'Keine Daten', 'Bitte zuerst eine Datei laden.')
            return
        self.status.set('Exportiere docs/index.html…')
        self.root.update()
        try:
            payload = prepare_chart_payload(self._data)
            html = generate_html(payload)
            path = export_html(html, payload=payload)
            self.status.set(f'GitHub-Pages-App exportiert: {path}')
            messagebox.showinfo(
                'GitHub Pages Export',
                'Die veröffentlichbare App wurde erstellt:\n\n'
                f'{path}\n\n'
                'In GitHub Pages danach als Quelle "main" und Ordner '
                '"/docs" auswählen. Der Link öffnet direkt diese App.')
        except (OSError, ValueError, KeyError) as e:
            messagebox.showerror('Fehler beim Export', str(e))
            self.status.set('Fehler beim Export.')


def main():
    root = tk.Tk()
    ViewerApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
