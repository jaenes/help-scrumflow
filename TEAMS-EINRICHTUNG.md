# ScrumFlow in Teams einrichten

Vom Demo-Modus zum echten Betrieb: Anmeldung über das Schulkonto, Daten im SharePoint des jeweiligen Klassenteams, App als Registerkarte im Kanal. Aufbau wie bei der Methodenbox – du brauchst die Rechte als Microsoft-365-Admin.

**So hängt alles zusammen (Weg A: Daten im Klassenteam)**

```
Teams-Klassenteam  ─ Kanal ─ Registerkarte „ScrumFlow“
   └─ lädt die Webseite (appUrl, z. B. GitHub Pages)
         ├─ Anmeldung: Nested App Authentication über das Teams-Konto
         ├─ Rollen: Teambesitzer:in = Lehrkraft, Mitglied = Schüler:in
         └─ Daten über Microsoft Graph in der SharePoint-Seite DIESES Teams
               ├─ ScrumFlow Projekte    – Projekt, Team, Betreuung, Sprints, Retros
               ├─ ScrumFlow Aufgaben    – Karten des Boards
               ├─ ScrumFlow Kommentare  – Kommentare (Autor:in setzt SharePoint)
               ├─ ScrumFlow Verlauf     – Stand-ups, Zeitleiste, Planning-Poker-Stimmen
               └─ Dokumente/ScrumFlow/<Projekt>/ – hochgeladene Dateien

Persönliche App (linke Leiste) = „Meine Projekte“ aus allen Klassenteams
```

Es gibt keinen eigenen Server und keine zentrale Liste: Jedes Klassenteam hat seine eigenen Listen. Wer das Team verlässt, verliert den Zugriff. Wird das Team archiviert oder gelöscht, gilt das auch für die Projekte.

**Was Weg A bedeutet:** Alle Mitglieder eines Teams haben in dessen SharePoint Bearbeitungsrechte. ScrumFlow zeigt Bearbeiten nur Projektmitgliedern, der Betreuung und den Teambesitzer:innen. Technisch könnte ein Teammitglied die Listen in SharePoint aber direkt ändern. Für echte Trennung zwischen Gruppen: pro Gruppe einen **privaten Kanal** anlegen und ScrumFlow dort als Registerkarte hinzufügen – dann liegen die Daten in der eigenen SharePoint-Seite des privaten Kanals (siehe „Private Projekte“ unten).

---

## 1. Webseite veröffentlichen

Wie bei der Methodenbox: eigenes GitHub-Repository `help-scrumflow`, **Settings → Pages → Deploy from a branch → main / (root)** → `https://<konto>.github.io/help-scrumflow/`. Das ist die **appUrl** (endet mit `/`). Eine leere Datei `.nojekyll` ins Repository legen.

Das Repository darf öffentlich sein: Es enthält nur Programmcode. `tenantId` und `clientId` in `config.json` sind keine Geheimnisse, Schülerdaten liegen nie bei GitHub. (Pages aus einem privaten Repository braucht ein bezahltes GitHub-Konto.)

## 2. App-Registrierung (Entra Admin Center)

Eigene Registrierung (empfohlen) – oder die der Methodenbox erweitern, wenn beide unter derselben Domain liegen.

1. **App-Registrierungen → Neue Registrierung**, Name `HeLP ScrumFlow`, *Nur Konten in diesem Organisationsverzeichnis*.
2. **Authentifizierung → Single-Page-Anwendung**, Umleitungs-URIs:
   - die appUrl
   - `brk-multihub://<domain>`, z. B. `brk-multihub://<konto>.github.io` (für die Anmeldung in Teams)
3. **API-Berechtigungen → Microsoft Graph → Delegiert**, danach **Administratorzustimmung erteilen**:

   | Berechtigung | wofür |
   |---|---|
   | `User.Read` | Name und Konto |
   | `Sites.ReadWrite.All` | Listen und Dateien im SharePoint des Klassenteams lesen und schreiben – nur dort, wo die Person ohnehin Zugriff hat |
   | `Sites.Manage.All` | die vier Listen beim ersten Öffnen im Team anlegen |
   | `GroupMember.Read.All` | Teammitglieder und Teambesitzer:innen (Auswahl von Projektteam und Betreuung, Lehrkraft-Rolle) |
   | `Team.ReadBasic.All` | persönliche App: in welchen Teams man ist |
   | `Channel.ReadBasic.All` | persönliche App: private Kanäle finden, in denen man Mitglied ist |
   | `ChannelMember.Read.All` | im privaten Kanal: nur dessen Mitglieder zur Auswahl anbieten |
   | `TeamsActivity.Send` | Benachrichtigungen im Teams-Aktivitätsfeed (optional, siehe unten) |

   Alle Berechtigungen sind delegiert: ScrumFlow kann nie mehr als die angemeldete Person.
4. Optional **Tokenkonfiguration → Gruppenanspruch** (Sicherheitsgruppen), falls Lehrkräfte auch ohne Besitzerrolle als Lehrkraft gelten sollen (siehe `gruppen.lehrkraefte`).
5. **Anwendungs-ID (Client)** und **Verzeichnis-ID (Mandant)** kopieren.

## 3. `config.json` ausfüllen

```json
{
  "appUrl": "https://<konto>.github.io/help-scrumflow/",
  "tenantId": "<Verzeichnis-ID>",
  "clientId": "<Anwendungs-ID>",
  "gruppen": { "lehrkraefte": "<Objekt-ID der Lehrkräfte-Gruppe, optional>" },
  "admins": ["vorname.nachname@schule.de"],
  "benachrichtigungen": true
}
```

- **admins:** Anmeldenamen (oder Objekt-IDs) der Scrum-Admins. Sie sehen den Menüpunkt **Verwaltung**, dürfen jedes Projekt steuern und Projekte abschließen (Bericht sichern, alle Daten löschen). Sie sehen die Projekte aller Klassenteams, in denen sie Mitglied sind.
- **benachrichtigungen:** erst auf `true` setzen, wenn `TeamsActivity.Send` mit Administratorzustimmung freigegeben ist – sonst scheitert die Anmeldung. Danach das Teams-Paket neu bauen (Schritt 4), weil das Manifest die Benachrichtigungsarten enthält.

Sobald `clientId` und `tenantId` gesetzt sind, schaltet ScrumFlow vom Demo- in den Microsoft-365-Modus. Mit `?demo=1` an der Adresse lässt sich der Demo-Modus weiter aufrufen.

## 4. Teams-App bauen und hochladen

```bash
python3 werkzeuge/teams-paket.py
```

Erzeugt `teams/HeLP-ScrumFlow.zip` (beim ersten Mal wird eine feste Teams-App-ID in `config.json` gespeichert). Dann im **Teams Admin Center → Teams-Apps → Apps verwalten → Upload new app**. Optional unter **Setuprichtlinien** links anheften.

Nach dem Hochladen die **App ID** aus dem Teams Admin Center (Detailseite der App) als `teams.katalogId` in `config.json` eintragen – Links in Benachrichtigungen brauchen sie.

Bei Änderungen am Manifest `teams.version` erhöhen und das neue ZIP über die vorhandene App hochladen. Änderungen nur an der Webseite brauchen kein neues Paket.

## 5. So nutzen es die Lehrkräfte

1. Im Klassenteam im Kanal oben auf **＋ → ScrumFlow**, Namen der Registerkarte wählen, speichern.
2. Beim ersten Öffnen legt ScrumFlow die vier Listen in der SharePoint-Seite des Teams an. Am besten öffnet das eine Teambesitzerin oder ein Teambesitzer zuerst.
3. Die Schüler:innen legen ihre Projekte an, wählen ihr Projektteam und die betreuende Lehrkraft (aus den Teambesitzer:innen).
   **Termine:** In der Lehrkraft-Ansicht über **📅 Termine festlegen** Projektstart, Abgabe und Sprints für mehrere Gruppen auf einmal festlegen („gleichmäßig aufteilen“ verteilt den Zeitraum auf n Sprints). Mit „Nur Lehrkräfte dürfen … ändern“ sind die Termine für die Schüler:innen gesperrt. Im Board zeigt eine Zeitleiste die Sprints und die Restzeit bis zur Abgabe; die Ampel warnt drei Tage vor der Abgabe.
4. Lehrkräfte sehen unter **Lehrkraft-Ansicht** die **Ampel**: alle Projekte (oder nur die selbst betreuten) mit Sprintstand, offenen Hindernissen, wartenden Abnahmen und letzter Aktivität – Problemfälle oben. Dazu Nachrichten als Stakeholder, Retros, Verlauf je Projekt und Bericht (PDF/CSV).
   Ampel rot: Sprint abgelaufen und nicht abgeschlossen, offenes Hindernis oder über 7 Tage keine Aktivität. Gelb: kein Sprint/Sprintziel, Abnahme wartet, 3–7 Tage ruhig oder mehr als die halbe Sprintzeit um und unter 25 % erledigt.
5. In der persönlichen App sehen Lehrkräfte alle betreuten Projekte aus allen Klassenteams.

## Private Projekte: ScrumFlow im privaten Kanal

Soll ein Projekt nur für die Gruppe sichtbar sein, legt die Gruppe (oder die Lehrkraft) im Klassenteam einen **privaten Kanal** an und fügt dort ScrumFlow als Registerkarte hinzu.

- Ein privater Kanal hat eine eigene SharePoint-Seite. ScrumFlow legt seine Listen dort an. Projekte darin sehen **nur die Mitglieder des Kanals** – Teambesitzer:innen, andere Lehrkräfte und Scrum-Admins nicht, solange sie nicht Mitglied des Kanals sind.
- Projektteam und Betreuung werden nur aus den Kanalmitgliedern ausgewählt. Als Lehrkraft gilt weiterhin, wer das Klassenteam besitzt. Ist noch keine Lehrkraft im Kanal, weist ScrumFlow beim Anlegen darauf hin.
- In der persönlichen App erscheint der Kanal als eigener Ort („BG 12b · 🔒 Gruppe 3“), im Board steht „🔒 privat“.
- Wer eine betreute Gruppe im privaten Kanal begleiten will, muss Mitglied des Kanals sein – dann erscheint das Projekt auch in der Lehrkraft-Ansicht der persönlichen App und in der Ampel.
- Ob Schüler:innen selbst private Kanäle anlegen dürfen, stellen Teambesitzer:innen in den Teameinstellungen ein (*Mitgliederberechtigungen*).

## 6. Benachrichtigungen im Aktivitätsfeed

Mit `benachrichtigungen: true` meldet ScrumFlow im Teams-Aktivitätsfeed (🔔):

| Anlass | an wen |
|---|---|
| Aufgabe geht nach „Review“ | betreuende Lehrkraft (Bitte um Abnahme) |
| Aufgabe abgenommen oder zurückgegeben | zuständige Person, sonst das Projektteam |
| Hindernis im Stand-up | betreuende Lehrkraft |
| Nachricht der Lehrkraft | Projektteam |
| Aufgabe zugewiesen | neue zuständige Person |
| Kommentar | zuständige Person (Kommentar einer Lehrkraft ohne Zuständige: Projektteam) |
| Sprint abgeschlossen | betreuende Lehrkraft |

Ein Klick öffnet ScrumFlow direkt beim Projekt bzw. bei der Aufgabe. Wer etwas selbst auslöst, bekommt keine Meldung. Jede Person kann die Meldungen in Teams unter *Einstellungen → Benachrichtigungen → Apps* abstellen.

Voraussetzungen: ScrumFlow ist im Klassenteam als Registerkarte installiert, `TeamsActivity.Send` ist freigegeben, im Manifest steht die `clientId` (macht `teams-paket.py` automatisch). Fehlt die Berechtigung, arbeitet ScrumFlow ohne Benachrichtigungen weiter.

## 7. Projekte abschließen (Scrum-Admin)

Unter **Verwaltung** wählen Admins Projekte aus (Filter: Suche, „ohne Aktivität seit …“) und schließen sie ab:

1. Der Projektbericht (User Story, Sprints, Beiträge, Retros, Aufgaben) wird als HTML-Datei im Dateien-Bereich des Klassenteams gesichert: `ScrumFlow/Archiv/<Projekt> <Datum>.html`.
2. Auf Wunsch werden die hochgeladenen Dateien (`ScrumFlow/<Projekt>`) gelöscht.
3. Projekt, Aufgaben, Kommentare, Stand-ups und Verlauf werden gelöscht.

Zur Sicherheit muss man „LÖSCHEN“ eintippen. Empfehlung: zum Schuljahresende alle Projekte abschließen, die Berichte verschwinden dann mit dem Klassenteam.

---

## Bekannte Grenzen und offene Punkte

- **Noch nicht im echten Mandanten getestet.** Der Demo-Modus ist geprüft (Board, Ziehen, Sprint Planning, Poker, Stand-up, Review, Retro, Ampel, Verwaltung, Benachrichtigungen als Hinweis, Handy). Die Konflikterkennung ist mit nachgebauten SharePoint-Antworten getestet. Die Graph-Aufrufe folgen der Methodenbox, sind aber neu – zuerst in einem Test-Team ausprobieren.
- **Benachrichtigungen** entstehen, wenn jemand in ScrumFlow etwas tut. Zeitgesteuerte Meldungen („Sprint endet morgen“) bräuchten einen Server; dafür gibt es „Erinnern“ im Board (Teams-Gruppenchat mit vorbereitetem Text).
- **Aktualisierung:** Änderungen anderer erscheinen nach spätestens 30 Sekunden (oder beim Zurückkehren zur Registerkarte).
- **Gleichzeitiges Bearbeiten:** ScrumFlow speichert Projekte und Aufgaben mit SharePoint-Versionsprüfung (ETag). Hat jemand anderes inzwischen gespeichert, werden die Änderungen Feld für Feld zusammengeführt. Nur wenn beide dasselbe Feld geändert haben (z. B. beide den Status), fragt ScrumFlow, welche Fassung gelten soll.
- **Scrum-Admins** erreichen nur Klassenteams, in denen sie Mitglied sind (delegierte Rechte).
- **Planning Poker** gleicht sich in Microsoft 365 alle 4 Sekunden ab (kein Echtzeitkanal). Für eine Gruppe am selben Tisch reicht das.
- **Bericht drucken/CSV** öffnet sich aus Teams heraus im Browser, weil Teams-Registerkarten nicht zuverlässig drucken oder herunterladen.
- **Dateien** bis 4 MB lassen sich direkt hochladen.
- **Datenschutz:** `datenschutz.html` ist ein Entwurf und vor dem Start abzustimmen.
