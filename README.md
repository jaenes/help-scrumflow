# HeLP ScrumFlow

Scrum-Projekte im Klassenteam – zum Scrum-Lernen gebaut: User Story, Product Backlog, Sprint Planning mit Sprintziel und Rollen (Product Owner, Scrum Master), Planning Poker, Kanban-Board mit Definition of Done, Stand-ups mit Hindernissen, Sprint Review mit Burndown und Abnahme durch die Lehrkraft, Retrospektive. Lehrkräfte sehen den Stand aller Schülerteams als Ampel, mit Verlauf und Bericht je Projekt.

Nachbau der Base44-App „ScrumFlow“ im Aufbau der HeLP Methodenbox: reine Webseite ohne Build-Schritt, Anmeldung über Teams, Daten im SharePoint des Klassenteams.

## Starten

```bash
python3 -m http.server 8418
```

Dann http://localhost:8418 öffnen. Solange `config.json` leer ist, läuft der **Demo-Modus** mit einer Beispielklasse. Oben rechts lässt sich zwischen Schüler:in (Mia Schneider) und Lehrkraft (Frau Berger, Teambesitzerin) wechseln. Änderungen bleiben im Browser, „Beispiel zurücksetzen“ im Fuß stellt den Anfang wieder her.

## Rollen und Rechte (Weg A)

| Wer | sieht | darf |
|---|---|---|
| Schüler:in im Projektteam | alle Projekte des Klassenteams | eigenes Projekt bearbeiten, Aufgaben, Sprints, Retro |
| andere Schüler:innen im Team | alle Projekte (nur lesen) | – |
| betreuende Lehrkraft | Projekt in „von mir betreut“ | alles im Projekt, Stakeholder-Nachricht, löschen |
| Teambesitzer:in | Lehrkraft-Ansicht mit allen Projekten | alles |

Die Betreuung wählen die Schüler:innen beim Anlegen aus den Teambesitzer:innen.

## Was sich gegenüber Base44 geändert hat

| Base44 | ScrumFlow für Teams |
|---|---|
| Lehrkraft-Passwort im Code | Lehrkraft = Teambesitzer:in (bzw. Lehrkräfte-Gruppe) |
| Teammitglieder per E-Mail eintippen | Auswahl aus den Mitgliedern des Klassenteams |
| „privates Projekt“ (nur in der App versteckt) | **privater Kanal**: echte Trennung über die eigene SharePoint-Seite des Kanals, nur Kanalmitglieder sehen das Projekt |
| Daten bei Base44 | SharePoint-Listen des Klassenteams |
| Dateien bei Base44 | Dateien-Bereich des Klassenteams, Ordner „ScrumFlow“ |
| E-Mail-Erinnerungen | Teams-Gruppenchat mit vorbereitetem Text |
| Sprint-Timer nur nach Tagen | Sprints in Stunden oder Tagen, Restzeit entsprechend |
| – | Burndown im Sprint Review, „Das hattet ihr euch vorgenommen“ aus der letzten Retro |
| Drag & Drop nur mit Maus | auch auf dem Tablet/Handy (gedrückt halten, dann ziehen) |
| – | **Sprint Planning**: Sprintziel, Product Owner, Scrum Master (Vorschlag rotiert), Aufgaben aus dem Backlog mit Story-Point-Summe |
| – | **Planning Poker** im Aufgabenfenster (nur für Aufgaben im Product Backlog): verdeckt wählen, aufdecken, Ausreißer erklären |
| – | **Stand-up** (geschafft / als Nächstes / Hindernis), offene Hindernisse oben im Board und bei der Lehrkraft |
| – | **Definition of Done** pro Projekt, Checkliste beim Verschieben nach „Erledigt“ |
| – | **Abnahme**: Lehrkraft nimmt Aufgaben aus „Review“ ab oder gibt sie mit Hinweis zurück |
| Lehrkraft-Karten | **Ampel-Übersicht** (Problemfälle oben), **Verlauf** mit Beiträgen pro Person, **Bericht** als PDF/CSV |
| E-Mail bei Kommentaren | **Teams-Aktivitätsfeed**: Abnahme, Rückmeldung, Hindernis, Nachricht, Zuweisung, Kommentar, Sprintende |
| Sprint-Timer | zusätzlich **Projektzeitraum** (Start/Abgabe) durch die Lehrkraft, für mehrere Gruppen auf einmal, sperrbar, mit Zeitleiste und Restzeit |
| – | **Gleichzeitiges Bearbeiten** ohne Datenverlust (ETag-Prüfung, Zusammenführen pro Feld, Rückfrage bei echtem Konflikt) |
| – | **Verwaltung** für Scrum-Admins: Projekte abschließen, Bericht sichern, Daten löschen |

## Dateien

| Datei | Inhalt |
|---|---|
| `index.html`, `css/app.css` | Seite und Gestaltung (hell/dunkel, Teams-Design) |
| `js/plattform.js` | Anmeldung, Teams-SDK, SharePoint über Microsoft Graph, Demo-Daten |
| `js/app.js` | Projekte, Board, Aufgaben, Sprint Planning, Poker, Stand-up, DoD, Sprint Review, Retro, Lehrkraft-Ampel, Verlauf, Bericht, Scrum-Ablauf, Teams-Konfiguration |
| `config.json` | Mandant, App-Registrierung, Teams-App-Daten |
| `teams/` | Manifest-Vorlage und Symbole |
| `werkzeuge/teams-paket.py` | baut `teams/HeLP-ScrumFlow.zip` |
| `werkzeuge/teams-symbole.swift` | erzeugt die Symbole aus dem HeLP-Baum |
| `datenschutz.html` | Datenschutzhinweise (Entwurf) |

Einrichtung in Teams: **[TEAMS-EINRICHTUNG.md](TEAMS-EINRICHTUNG.md)**.

## Datenmodell

Projekt (`ScrumFlow Projekte`, Feld `Daten` als JSON): `name, kuerzel, userStory, farbe, mitglieder[{id,name,mail}], betreuung, sprintAktuell, sprints[{nr,start,ende}], retros[{sprint,gut,schwierig,besser,datum,von}], nachricht{text,von,datum}`

Aufgabe (`ScrumFlow Aufgaben`, `ProjektId` + `Daten`): `titel, beschreibung, status (backlog|todo|arbeit|review|erledigt), prio, punkte, sprint, zustaendig, reihenfolge, dateien[{name,url}], erledigtAm`

Kommentar (`ScrumFlow Kommentare`): `ProjektId, AufgabeId, Text` – Autor:in und Zeit aus SharePoint.

Im Speicher tragen Projekte und Aufgaben zusätzlich `_v` (SharePoint-ETag) und `_b` (Stand beim Öffnen) für die Konflikterkennung – beides wird nicht gespeichert.

Verlauf (`ScrumFlow Verlauf`, `ProjektId` + `Art` + `Daten`): `standup {sprint, gemacht, naechstes, hindernis, geloest}`, `ereignis {text, aufgabeId}`, `poker {aufgabeId, runde, wert}` – Autor:in und Zeit aus SharePoint. Ein Eintrag pro Vorgang, damit gleichzeitiges Arbeiten nichts überschreibt.

Projekt zusätzlich: `dod[]`, `sprints[].ziel/po/sm`, `zeitraum {start, ende, von}`, `termineFest`, `kanalId` (für Links in Benachrichtigungen). Aufgabe zusätzlich: `abgenommen {von, datum}`, `poker {runde, aufgedeckt}`.
