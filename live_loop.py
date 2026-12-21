#!/usr/bin/env python3
"""
Live-Schleife für GitHub Actions.

Läuft mehrere Stunden und holt alle paar Minuten die aktuellen Messwerte
(getstationsdata, nur 1 API-Aufruf pro Runde). Die letzten 48 Stunden werden als
kleine Datei ``live.json`` auf dem Branch ``live`` veröffentlicht (jedes Mal ein
einzelner, überschriebener Commit – der Verlauf des Repos wächst dadurch nicht).
Die Seite fragt diese Datei regelmäßig ab und fügt die Werte ohne Neuladen ein.

Innenraum-Module werden wie im Haupt-Export verschlüsselt (gleiches Format,
aber fester Salt, damit der Browser den Schlüssel nur einmal ableiten muss).

Umgebungsvariablen:
  NETATMO_CLIENT_ID, NETATMO_CLIENT_SECRET, NETATMO_REFRESH_TOKEN
  NETATMO_VIEWER_PASSWORD     Passwort der Innenraum-Daten
  GITHUB_TOKEN, GITHUB_REPOSITORY   zum Veröffentlichen (Actions setzt sie)
  GH_PAT                      optional: rotiert das Refresh-Token-Secret sofort
  LIVE_RUN_MINUTES            Laufzeit (Standard 340)
  LIVE_INTERVAL_SECONDS       Abstand der Abrufe (Standard 120)
"""

import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

import fetch_and_export as fx
import heating
import password_lock

RUN_MINUTES = float(os.environ.get('LIVE_RUN_MINUTES', '340'))
INTERVAL_S = float(os.environ.get('LIVE_INTERVAL_SECONDS', '120'))
KEEP_MS = 48 * 3600 * 1000
LIVE_TYPES = ('Temperature', 'Humidity', 'CO2', 'Pressure', 'Noise')
LIVE_BRANCH = 'live'
DATA_FILE = Path(__file__).resolve().parent / 'docs' / 'data.json'


def live_salt() -> bytes:
    """Fester (nicht geheimer) Salt, damit der Browser den Schlüssel cachen kann."""
    return password_lock.fixed_salt()


class Auth:
    def __init__(self, client_id: str, client_secret: str, refresh_token: str):
        self.client_id = client_id
        self.client_secret = client_secret
        self.refresh_token = refresh_token
        self.access_token = ''
        self.expires_at = 0.0

    def refresh(self) -> None:
        resp = fx._post_form(fx._TOKEN_URL, {
            'grant_type': 'refresh_token',
            'refresh_token': self.refresh_token,
            'client_id': self.client_id,
            'client_secret': self.client_secret,
        })
        self.access_token = resp['access_token']
        self.refresh_token = resp['refresh_token']
        self.expires_at = time.time() + int(resp.get('expires_in', 10800))
        # Neues Token sofort sichern (Rotation!): Ausgabe + Secret
        fx._persist_rotated_refresh_token(self.refresh_token)
        _set_secret(self.refresh_token)
        print('Token erneuert.', flush=True)

    def ensure(self) -> str:
        if not self.access_token or self.expires_at - time.time() < 600:
            self.refresh()
        return self.access_token


def _set_secret(token: str) -> None:
    pat = os.environ.get('GH_PAT', '').strip()
    repo = os.environ.get('GITHUB_REPOSITORY', '').strip()
    if not pat or not repo:
        return
    try:
        subprocess.run(
            ['gh', 'secret', 'set', 'NETATMO_REFRESH_TOKEN', '--body', token,
             '--repo', repo],
            env={**os.environ, 'GH_TOKEN': pat}, check=True,
            capture_output=True, text=True, timeout=60)
    except Exception as exc:  # noqa: BLE001
        print(f'WARNUNG: Secret konnte nicht aktualisiert werden: {type(exc).__name__}',
              flush=True)


def seed_store(store: dict) -> None:
    """Füllt den Speicher mit den letzten 48 h aus docs/data.json."""
    if not DATA_FILE.exists():
        return
    cutoff = int(time.time() * 1000) - KEEP_MS
    try:
        rows = json.loads(DATA_FILE.read_text(encoding='utf-8'))
    except (OSError, json.JSONDecodeError) as exc:
        print(f'WARNUNG: data.json nicht lesbar: {exc}', flush=True)
        return
    for row in rows:
        if row['ts'] >= cutoff and row['sensor'] in LIVE_TYPES:
            store.setdefault((row['sensor'], row['module']), {})[row['ts']] = row['value']
    print(f'Live-Speicher aus data.json: {sum(len(v) for v in store.values())} Punkte.',
          flush=True)


def poll(access_token: str, store: dict) -> int:
    """Liest den aktuellen Stand aller Module; gibt die Zahl neuer Punkte zurück."""
    added = 0
    for device in fx.get_stations(access_token):
        nodes = [(device.get('module_name', 'Indoor'), device)]
        nodes += [(m.get('module_name', m['_id']), m) for m in device.get('modules', [])]
        for name, node in nodes:
            dashboard = node.get('dashboard_data') or {}
            stamp = dashboard.get('time_utc')
            if not stamp:
                continue
            ts = int(stamp) * 1000
            for sensor in LIVE_TYPES:
                value = dashboard.get(sensor)
                if value is None or sensor not in node.get('data_type', []):
                    continue
                series = store.setdefault((sensor, name), {})
                if ts not in series:
                    series[ts] = value
                    added += 1
    return added


def build_live(store: dict, heat_store: dict | None = None,
               control: dict | None = None) -> dict:
    now_ms = int(time.time() * 1000)
    cutoff = now_ms - KEEP_MS
    chart: dict = {}
    for (sensor, module), points in list(store.items()):
        for ts in [t for t in points if t < cutoff]:
            del points[ts]
        if points:
            chart.setdefault(sensor, {})[module] = sorted(
                [ts, value] for ts, value in points.items())
    modules = sorted({m for per in chart.values() for m in per})
    public, locked, locked_modules = password_lock.split_locked_modules(chart, modules)
    out: dict = {'updated': now_ms, 'data': public}
    if locked_modules:
        out['locked_modules'] = locked_modules
        password = password_lock.get_viewer_password()
        if password and locked:
            out['locked_enc'] = password_lock.encrypt_json(
                locked, password, salt=live_salt())
    if heat_store and any(s for e in heat_store.values() for s in e.values()):
        heating.trim(heat_store, KEEP_MS)
        password = password_lock.get_viewer_password()
        if password:
            out['heating_enc'] = password_lock.encrypt_json(
                heat_store, password, salt=live_salt())
    if control:
        password = password_lock.get_viewer_password()
        if password:
            out['control_enc'] = password_lock.encrypt_json(
                control, password, salt=live_salt())
    return out


def publish(live: dict) -> None:
    text = json.dumps(live, ensure_ascii=False, separators=(',', ':'))
    token = os.environ.get('GITHUB_TOKEN', '').strip()
    repo = os.environ.get('GITHUB_REPOSITORY', '').strip()
    if not token or not repo:
        target = Path(__file__).resolve().parent / 'docs' / 'live.json'
        target.write_text(text, encoding='utf-8')
        print(f'live.json lokal geschrieben ({len(text) // 1024} KB).', flush=True)
        return
    tmp = Path(tempfile.mkdtemp(prefix='live-'))
    try:
        (tmp / 'live.json').write_text(text, encoding='utf-8')

        def git(*args: str) -> None:
            result = subprocess.run(['git', *args], cwd=tmp, capture_output=True,
                                    text=True, timeout=120)
            if result.returncode != 0:
                raise RuntimeError(
                    f'git {args[0]} fehlgeschlagen: '
                    f'{result.stderr.replace(token, "***").strip()[:300]}')

        git('init', '-q')
        git('checkout', '-q', '-b', LIVE_BRANCH)
        git('add', 'live.json')
        git('-c', 'user.name=GitHub Actions', '-c', 'user.email=actions@github.com',
            'commit', '-q', '-m', 'live')
        git('push', '-q', '--force',
            f'https://x-access-token:{token}@github.com/{repo}.git', LIVE_BRANCH)
        print(f'live.json veröffentlicht ({len(text) // 1024} KB).', flush=True)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def main() -> None:
    client_id = os.environ.get('NETATMO_CLIENT_ID', '').strip()
    client_secret = os.environ.get('NETATMO_CLIENT_SECRET', '').strip()
    refresh_token = os.environ.get('NETATMO_REFRESH_TOKEN', '').strip()
    if not (client_id and client_secret and refresh_token):
        print('FEHLER: Zugangsdaten fehlen.', file=sys.stderr)
        sys.exit(1)

    auth = Auth(client_id, client_secret, refresh_token)
    deadline = time.time() + RUN_MINUTES * 60
    store: dict = {}
    seed_store(store)
    failures = 0
    first = True
    heat_rooms: list = []
    heat_store: dict = {}
    heat_ok = True
    published_token = ''
    while True:
        started = time.time()
        try:
            token = auth.ensure()
            added = poll(token, store)
            if heat_ok:
                try:
                    if not heat_rooms:
                        heat_rooms = heating.list_rooms(fx._api_get, token)
                        if not heat_rooms:
                            raise heating.HeatingUnavailable('keine Heizungsräume')
                    added += heating.poll_status(fx._api_get, token, heat_rooms, heat_store)
                except heating.HeatingUnavailable as problem:
                    heat_ok = False
                    print(f'Heizung übersprungen: {problem}', flush=True)
                except Exception as exc:  # noqa: BLE001  (Heizung darf Wetterdaten nie stoppen)
                    print(f'WARNUNG Heizung: {type(exc).__name__}: {exc}', flush=True)
            # Auch bei neuem Token veröffentlichen, sonst kann die Seite nicht steuern
            if added or first or token != published_token:
                control = (heating.control_data(heat_rooms, token, auth.expires_at)
                           if heat_rooms else None)
                publish(build_live(store, heat_store, control))
                published_token = token
                first = False
            print(f'Runde ok: {added} neue Punkte.', flush=True)
            failures = 0
        except Exception as exc:  # noqa: BLE001
            failures += 1
            print(f'WARNUNG Runde fehlgeschlagen ({failures}): '
                  f'{type(exc).__name__}: {exc}', flush=True)
            if failures >= 10:
                print('FEHLER: zu viele Fehlschläge in Folge.', file=sys.stderr)
                sys.exit(1)
        wait = INTERVAL_S - (time.time() - started)
        if time.time() + max(wait, 0) >= deadline:
            break
        time.sleep(max(wait, 5))
    print('Laufzeit erreicht – Ende der Live-Schleife.', flush=True)


if __name__ == '__main__':
    main()
