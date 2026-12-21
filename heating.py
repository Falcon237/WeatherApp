#!/usr/bin/env python3
"""
Heizungsdaten (Netatmo Energy: smarte Heizkörperventile / Thermostate).

Braucht beim Netatmo-Token den Bereich ``read_thermostat`` (zusätzlich zu
``read_station``). Ohne diesen Bereich liefern alle Funktionen hier eine leere
Auswahl und eine verständliche Meldung – der Rest der App läuft unverändert.

Datenform (überall gleich):
    {raumname: {'temperature': [[ts_ms, °C], ...],
                'setpoint':    [[ts_ms, °C], ...],
                'power':       [[ts_ms, 0..100], ...]}}

Die HTTP-Funktion wird übergeben (``api_get(url, params, token)``), damit dieses
Modul nicht von fetch_and_export abhängt.

Selbsttest (zeigt, was dein Konto liefert):
    python heating.py          # liest Zugangsdaten wie fetch_and_export.py
"""

from __future__ import annotations

import time
from urllib import error as urllib_error

HOMESDATA_URL = 'https://api.netatmo.com/api/homesdata'
HOMESTATUS_URL = 'https://api.netatmo.com/api/homestatus'
ROOMMEASURE_URL = 'https://api.netatmo.com/api/getroommeasure'
MEASURE_URL = 'https://api.netatmo.com/api/getmeasure'

HEAT_MODULE_TYPES = {'NRV', 'NATherm1'}   # Heizkörperventil, Thermostat
SAMPLE_MIN_GAP_MS = 10 * 60 * 1000         # unveränderte Werte höchstens alle 10 min


class HeatingUnavailable(Exception):
    """Kein Zugriff (meist: Token ohne read_thermostat) oder keine Heizung."""


def _explain(error: Exception) -> str:
    if isinstance(error, urllib_error.HTTPError) and error.code in (401, 403):
        return ('Zugriff verweigert – der Refresh-Token braucht den Bereich '
                '"read_thermostat" (neu autorisieren).')
    return f'{type(error).__name__}: {error}'


def list_rooms(api_get, token: str) -> list[dict]:
    """Räume mit Heizkörperventilen/Thermostat: [{home_id, room_id, name, modules}]."""
    try:
        body = api_get(HOMESDATA_URL, {}, token).get('body', {})
    except Exception as error:  # noqa: BLE001
        raise HeatingUnavailable(_explain(error)) from error
    rooms: list[dict] = []
    for home in body.get('homes', []):
        modules = {m['id']: m for m in home.get('modules', []) if 'id' in m}
        for room in home.get('rooms', []):
            heat = [modules[i] for i in room.get('module_ids', [])
                    if i in modules and modules[i].get('type') in HEAT_MODULE_TYPES]
            if heat or room.get('type') == 'heating':
                rooms.append({
                    'home_id': home['id'], 'room_id': room['id'],
                    'name': room.get('name') or room['id'],
                    'modules': heat,
                })
    return rooms


def _parse_blocks(body, keys: list[str]) -> dict[str, list]:
    """getroommeasure/getmeasure-Antwort -> {key: [[ts_ms, value], ...]}."""
    out: dict[str, list] = {k: [] for k in keys}
    for block in body or []:
        beg = block.get('beg_time')
        step = block.get('step_time') or 1800
        if beg is None:
            continue
        for i, row in enumerate(block.get('value', [])):
            ts = int((beg + i * step) * 1000)
            for key, value in zip(keys, row):
                if value is not None:
                    out[key].append([ts, value])
    return out


def _measure(api_get, token, room, types: list[str], scale: str,
             start_s: int, end_s: int) -> dict[str, list]:
    body = api_get(ROOMMEASURE_URL, {
        'home_id': room['home_id'], 'room_id': room['room_id'],
        'scale': scale, 'type': ','.join(types),
        'date_begin': start_s, 'date_end': end_s,
        'limit': 1024, 'real_time': 'true',
    }, token).get('body')
    return _parse_blocks(body, types)


def _power_history(api_get, token, room, scale, start_s, end_s) -> list:
    """Heizleistung (0–100 %). Mehrere Wege, weil Netatmo sie nicht überall liefert."""
    try:
        series = _measure(api_get, token, room, ['heating_power_request'],
                          scale, start_s, end_s)['heating_power_request']
        series = [[t, v] for t, v in series if 0 <= v <= 100]
        if series:
            return series
    except Exception:  # noqa: BLE001
        pass
    # Ventil direkt über getmeasure (Ventil hängt am Relais/Bridge)
    per_module = []
    for module in room.get('modules', []):
        if not module.get('bridge'):
            continue
        try:
            body = api_get(MEASURE_URL, {
                'device_id': module['bridge'], 'module_id': module['id'],
                'scale': scale, 'type': 'heating_power_request',
                'date_begin': start_s, 'date_end': end_s,
                'limit': 1024, 'real_time': 'true',
            }, token).get('body')
            series = [[t, v] for t, v in
                      _parse_blocks(body, ['p'])['p'] if 0 <= v <= 100]
            if series:
                per_module.append(series)
        except Exception:  # noqa: BLE001
            continue
    if not per_module:
        return []
    merged: dict[int, list] = {}
    for series in per_module:
        for t, v in series:
            merged.setdefault(t, []).append(v)
    return [[t, sum(v) / len(v)] for t, v in sorted(merged.items())]


def fetch_history(api_get, token: str, days: int = 10,
                  scale: str = '30min') -> tuple[list[dict], dict]:
    """Verlauf aller Heizungsräume. Gibt (Räume, Daten) zurück; wirft HeatingUnavailable."""
    rooms = list_rooms(api_get, token)
    if not rooms:
        raise HeatingUnavailable('Keine Räume mit Heizkörperventilen gefunden.')
    end_s = int(time.time())
    start_s = end_s - days * 86400
    data: dict = {}
    for room in rooms:
        entry = {'temperature': [], 'setpoint': [], 'power': []}
        try:
            got = _measure(api_get, token, room, ['temperature', 'sp_temperature'],
                           scale, start_s, end_s)
            entry['temperature'] = got['temperature']
            entry['setpoint'] = got['sp_temperature']
        except Exception as error:  # noqa: BLE001
            print(f'  Heizung {room["name"]}: Verlauf nicht abrufbar ({_explain(error)})')
        entry['power'] = _power_history(api_get, token, room, scale, start_s, end_s)
        data[room['name']] = entry
        print(f'  Heizung {room["name"]}: {len(entry["temperature"])} Ist, '
              f'{len(entry["setpoint"])} Soll, {len(entry["power"])} Leistung')
    return rooms, data


def poll_status(api_get, token: str, rooms: list[dict], store: dict) -> int:
    """Aktueller Stand per homestatus (1 Aufruf je Haus); ergänzt ``store`` und
    gibt die Zahl neuer Punkte zurück."""
    added = 0
    now_ms = int(time.time() * 1000)
    names = {(r['home_id'], r['room_id']): r['name'] for r in rooms}
    for home_id in sorted({r['home_id'] for r in rooms}):
        body = api_get(HOMESTATUS_URL, {'home_id': home_id}, token).get('body', {})
        for room in body.get('home', {}).get('rooms', []):
            name = names.get((home_id, room.get('id')))
            if not name:
                continue
            entry = store.setdefault(
                name, {'temperature': [], 'setpoint': [], 'power': []})
            for key, field in (('temperature', 'therm_measured_temperature'),
                               ('setpoint', 'therm_setpoint_temperature'),
                               ('power', 'heating_power_request')):
                value = room.get(field)
                if value is None:
                    continue
                series = entry[key]
                if series and series[-1][1] == value and \
                        now_ms - series[-1][0] < SAMPLE_MIN_GAP_MS:
                    continue
                series.append([now_ms, value])
                added += 1
    return added


def control_data(rooms: list[dict], access_token: str, expires_at: float) -> dict:
    """Was die Website zum Setzen der Solltemperatur braucht (nur verschlüsselt
    veröffentlichen!). Zum Schreiben braucht das Token ``write_thermostat``."""
    return {
        'token': access_token,
        'expires': int(expires_at * 1000),
        'rooms': {r['name']: {'home_id': r['home_id'], 'room_id': r['room_id']}
                  for r in rooms},
    }


def trim(store: dict, keep_ms: int) -> None:
    cutoff = int(time.time() * 1000) - keep_ms
    for entry in store.values():
        for key, series in entry.items():
            entry[key] = [p for p in series if p[0] >= cutoff]


if __name__ == '__main__':
    import fetch_and_export as fx

    cid, secret, refresh = (fx._load_local_creds().get(k, '') for k in
                            ('client_id', 'client_secret', 'refresh_token'))
    import os
    cid = os.environ.get('NETATMO_CLIENT_ID', cid)
    secret = os.environ.get('NETATMO_CLIENT_SECRET', secret)
    refresh = os.environ.get('NETATMO_REFRESH_TOKEN', refresh)
    access, new_refresh = fx.refresh_access_token(cid, secret, refresh)
    fx._persist_rotated_refresh_token(new_refresh)
    try:
        found, history = fetch_history(fx._api_get, access, days=2)
        live: dict = {}
        print('Live-Status:', poll_status(fx._api_get, access, found, live), 'Punkte')
        for name, entry in live.items():
            print(' ', name, {k: (v[-1][1] if v else None) for k, v in entry.items()})
    except HeatingUnavailable as problem:
        print('Heizung nicht verfügbar:', problem)
