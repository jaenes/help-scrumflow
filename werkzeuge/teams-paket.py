#!/usr/bin/env python3
"""Baut das Teams-App-Paket teams/HeLP-ScrumFlow.zip aus config.json.

Aufruf im Projektordner:  python3 werkzeuge/teams-paket.py

Das ZIP wird im Teams Admin Center unter „Teams-Apps → Apps verwalten →
Hochladen“ für die ganze Schule bereitgestellt.
"""
import json
import uuid
import zipfile
from pathlib import Path
from urllib.parse import urlparse

wurzel = Path(__file__).resolve().parent.parent
config_datei = wurzel / 'config.json'
config = json.loads(config_datei.read_text(encoding='utf-8'))
teams = config.setdefault('teams', {})

fehler = []
app_url = config.get('appUrl', '').strip()
if not app_url.startswith('https://'):
    fehler.append('appUrl muss eine https-Adresse sein (z. B. https://name.github.io/help-scrumflow/).')
if not config.get('clientId'):
    fehler.append('clientId fehlt (Anwendungs-ID aus der App-Registrierung).')
if fehler:
    raise SystemExit('config.json unvollständig:\n- ' + '\n- '.join(fehler))
if not app_url.endswith('/'):
    app_url += '/'

# Die Teams-App-ID muss stabil bleiben, sonst entsteht beim Aktualisieren eine zweite App
if not teams.get('appId'):
    teams['appId'] = str(uuid.uuid4())
    config_datei.write_text(json.dumps(config, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print('Neue Teams-App-ID in config.json gespeichert:', teams['appId'])

werte = {
    'version': teams.get('version', '1.0.0'),
    'appId': teams['appId'],
    'entwickler': teams.get('entwickler', 'HeLP-Team'),
    'kurzname': teams.get('kurzname', 'ScrumFlow'),
    'langname': teams.get('langname', 'HeLP ScrumFlow'),
    'appUrl': app_url,
    'domain': urlparse(app_url).hostname,
    'clientId': config.get('clientId', ''),
}
manifest = (wurzel / 'teams' / 'manifest.vorlage.json').read_text(encoding='utf-8')
for k, v in werte.items():
    manifest = manifest.replace('{{' + k + '}}', v)
json.loads(manifest)  # prüft, ob gültiges JSON entstanden ist

ziel = wurzel / 'teams' / 'HeLP-ScrumFlow.zip'
with zipfile.ZipFile(ziel, 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('manifest.json', manifest)
    z.write(wurzel / 'teams' / 'color.png', 'color.png')
    z.write(wurzel / 'teams' / 'outline.png', 'outline.png')
print(f'Fertig: {ziel.relative_to(wurzel)}  (Version {werte["version"]}, Domain {werte["domain"]})')
print('Bei Änderungen am Manifest vorher teams.version in config.json erhöhen.')
