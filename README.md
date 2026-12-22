# Zählererfassung Gartenbad St. Jakob

Web-App für den Zähler-Rundgang. Sie läuft auf einem Windows-Tablet (Edge oder Chrome) und auf Android (Chrome), auch ohne Empfang. Es gibt keine Datenbank und keinen Login. Die Ablesungen bleiben auf dem Gerät, die Excel-Datei `Zaehler_GstJakob.xlsx` ist Konfiguration und Sicherung.

Dieses Repository enthält nur die App. Zählerliste und Ablesungen gehören **nicht** hierher, weil eine GitHub-Pages-Seite öffentlich ist.

## 1. Auf GitHub aufschalten (einmalig)
1. Auf GitHub ein neues Repository anlegen, z.B. `zaehlererfassung` (Public).
2. **Add file → Upload files**: alle Dateien und Ordner dieses Pakets hochladen (`index.html`, `app.js`, `sw.js`, `manifest.webmanifest`, `README.md`, Ordner `icons` und `lib`). Dann **Commit changes**.
3. **Settings → Pages**: Source «Deploy from a branch», Branch `main`, Ordner `/ (root)`, **Save**.
4. Nach 1–2 Minuten ist die App erreichbar unter `https://<konto>.github.io/zaehlererfassung/`.

## 2. Windows-Tablet einrichten
1. Einen Ordner anlegen, z.B. `Dokumente\Zaehlererfassung\daten`, und `Zaehler_GstJakob.xlsx` hineinlegen. Liegt der Ordner auf OneDrive oder einem Netzlaufwerk, ist er automatisch gesichert.
2. Die Adresse in Edge oder Chrome öffnen und über das Menü **Apps → Diese Seite als App installieren** wählen.
3. In der App **Ordner wählen**, den Ordner `daten` auswählen und den Zugriff erlauben. Danach das Excel einlesen.
4. Die App speichert direkt in diesen Ordner:
   - `Zaehler_GstJakob.xlsx`: wird bei jedem Speichern aktualisiert
   - `Sicherung\`: vorherige Fassungen, die letzten 30
   - `Protokolle\`: PDF pro Rundgang
5. Nach einem Neustart fragt der Browser je nach Einstellung einmal nach dem Zugriff. Dann **Zugriff erlauben** antippen.

## 3. Android einrichten
1. Die Adresse in Chrome öffnen, Menü **⋮ → App installieren** (oder «Zum Startbildschirm hinzufügen»).
2. **Excel einlesen** und die Datei auswählen.
3. Beim Speichern landet die Datei im Download-Ordner. Die alte Datei damit ersetzen.

## 4. Rundgang
1. **Neuer Rundgang**: Art wählen (Halbmonatlich, Monatlich, Zwischenablesung), Datum und Kürzel. Die App schlägt die Periode vor und weist darauf hin, wenn das Datum mehr als 2 Tage vom Soll abweicht.
2. Block für Block ablesen: Kasse, Familienbad, Restaurant/KB, Tribüne, Betriebsgebäude, Diverse. Jede Eingabe wird sofort auf dem Gerät gespeichert. Mit «Enter» geht es zum nächsten Zähler.
3. **Abschluss**: Die App zeigt fehlende und auffällige Werte. «Abschliessen» speichert die Excel-Datei und das PDF. Erst dann ist der Rundgang gesichert.

Ein unterbrochener Rundgang lässt sich auf der Übersicht fortsetzen.

### Prüfung bei der Eingabe
| Farbe | Bedeutung | Was tun |
|---|---|---|
| grün | plausibel | nichts |
| gelb «prüfen» | z.B. Dezimalstellen fehlen, andere Stellenzahl, Verbrauch über 3 × Richtwert, Zähler läuft, der sonst stillsteht | am Zähler nachsehen, dann «Wert stimmt» anhaken |
| rot «auffällig» | Stand tiefer als der letzte, Komma vergessen | korrigieren, oder Bemerkung schreiben und bestätigen |
| rot «nicht gespeichert» | ungültige Eingabe, z.B. Buchstaben oder zu viele Stellen bei geprüftem Format | korrigieren |

Weitere Knöpfe pro Zähler:
- **Unverändert**: übernimmt den letzten Stand
- **Nicht ablesbar** und **Störung**: kein Stand, Bemerkung erwünscht
- **Zählerwechsel**: Endstand alt, Anfangsstand neu und neue Nummer erfassen
- **Zurücksetzen**

## 5. Die Excel-Datei pflegen
- **Konfig**: eine Zeile pro Zähler.
  - Die **ID nie ändern**. Ein neuer Zähler bekommt eine neue ID.
  - Nicht löschen, sondern `Aktiv = nein` setzen.
  - `Position` bestimmt die Reihenfolge.
  - `Vorkomma` und `Nachkomma` sind die Stellen am Zähler. `Format_geprueft = ja` sperrt Eingaben mit falscher Stellenzahl, `nein` warnt nur.
- **Richtwerte**: Tagesverbrauch pro Monat in Zählereinheit (vor Faktor), aus 2026. Leere Zelle = kein Richtwert.
- **Ablesungen**: schreibt die App. Korrekturen sind möglich und werden beim nächsten Einlesen übernommen.
- Nur die **neuste** Datei bearbeiten, also die nach dem letzten Rundgang gespeicherte. Danach in der App einlesen. Die App zeigt vorher, was sich ändert.
- Die Datei nicht in Excel offen lassen, während die App speichert.
- Die App schreibt die Datei ohne Formatierung (Farben, fette Kopfzeile) neu. Inhalt und Spalten bleiben gleich.

## 6. Neue Version der App
Geänderte Dateien hochladen und in `sw.js` die Zeile `const CACHE = 'zaehlererfassung-v…'` hochzählen. Die Geräte laden die neue Version beim nächsten Öffnen mit Verbindung.

Bibliotheken im Ordner `lib`: SheetJS 0.18.5 (Apache-2.0), jsPDF 2.5.2 und jspdf-autotable 3.8.4 (MIT).
