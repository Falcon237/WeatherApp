# WeatherApp
Netatmo WeatherApp

Die GitHub-Pages-Daten werden automatisch alle fünf Minuten über GitHub Actions
mit Netatmo abgeglichen. Geöffnete Live-Karussellseiten prüfen minütlich eine
kleine Versionsdatei und laden sich bei neuen veröffentlichten Daten neu.
GitHub Actions kann geplante Workflows frühestens alle fünf Minuten ausführen;
der tatsächliche Start kann sich zusätzlich verzögern.

Für den Workflow müssen `NETATMO_CLIENT_ID`, `NETATMO_CLIENT_SECRET`,
`NETATMO_REFRESH_TOKEN` und `NETATMO_VIEWER_PASSWORD` als Repository-Secrets
gesetzt sein. `NETATMO_VIEWER_PASSWORD` ist dasselbe Passwort, das zum
Entsperren der verschlüsselten Innenraumdaten in der Website verwendet wird.
`GH_PAT` muss ein Fine-grained Personal Access Token sein, auf das Repository
`WeatherApp` beschränkt sein und die Repository-Berechtigung **Secrets: Read and
write** besitzen, damit der Workflow den von Netatmo erneuerten Refresh-Token
zurückschreiben kann.

## Heizung steuern

Nach dem Entsperren mit dem Innenraum-Passwort lässt sich auf der Heizungsseite
jedes Raums eine Wunschtemperatur setzen (Gültigkeit wählbar, Standard 12 h).
Die Seite fragt den gültigen Stand direkt bei Netatmo ab; spätere Änderungen in
der Netatmo-App oder am Ventil gewinnen. Dafür muss
`NETATMO_REFRESH_TOKEN` die Bereiche `read_station`, `read_thermostat` und
`write_thermostat` haben. Die Live-Schleife legt den kurzlebigen Netatmo-Zugang
verschlüsselt in `live.json` ab; die Steuerung geht daher nur, solange sie läuft.
Wer das Passwort kennt oder errät, kann die Heizung verstellen.
