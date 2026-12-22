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

## 2b. Windows ohne GitHub (lokal)
Den Inhalt dieses Pakets in einen festen Ordner kopieren, z.B. `Dokumente\Zaehlererfassung\app`, und `index.html` mit Edge oder Chrome öffnen. Dafür eine Desktop-Verknüpfung anlegen. Die App funktioniert gleich, lässt sich aber nicht als App installieren. Den App-Ordner danach nicht mehr verschieben, sonst muss das Excel neu eingelesen werden. Für eine neue Version die Dateien im Ordner ersetzen.

## 3. Android einrichten
1. Die Adresse in Chrome öffnen, Menü **⋮ → App installieren** (oder «Zum Startbildschirm hinzufügen»).
2. **Excel einlesen** und die Datei auswählen.
3. Beim Speichern landet die Datei im Download-Ordner. Die alte Datei damit ersetzen.

## 4. Übersicht
- **Neuer Rundgang / Rundgang fortsetzen**: zeigt die nächste Soll-Ablesung (1.3.–31.10. halbmonatlich, sonst monatlich) bzw. den Fortschritt des offenen Rundgangs.
- **Auswertung** und **Verlauf und PDF** (mit E-Mail und PDF des letzten Rundgangs).
- Statuszeile: Anzahl Zähler, Ordner, letzte Sicherung. Grün = alles gesichert, gelb = letzter Rundgang noch nicht im Excel.
- **Daten und Einstellungen** (zugeklappt): Excel einlesen und speichern, Ordner, E-Mail-Empfänger, Daten löschen. Hinweise, die eine Aktion verlangen (Excel im Ordner neuer, nicht gesichert), erscheinen oben mit eigenem Knopf.

## 4b. Rundgang
1. **Neuer Rundgang**: Art wählen (Halbmonatlich, Monatlich, Zwischenablesung), Datum und Kürzel. Die App schlägt die Periode vor und weist darauf hin, wenn das Datum mehr als 2 Tage vom Soll abweicht.
2. Block für Block ablesen: Kasse, Familienbad, Restaurant/KB, Tribüne, Betriebsgebäude, Diverse. Jede Eingabe wird sofort auf dem Gerät gespeichert. Mit «Enter» geht es zum nächsten Zähler.
3. **Abschluss**: Die App zeigt fehlende und auffällige Werte. «Abschliessen» muss noch einmal bestätigt werden. Danach speichert die App die Excel-Datei und das PDF. Erst dann ist der Rundgang gesichert.
4. **E-Mail senden** (nach dem Abschluss oder im Verlauf):
   - **Android**: Das Teilen-Menü öffnet sich mit Excel und PDF als Anhang. Dort «Gmail» wählen.
   - **Windows**: Gmail öffnet sich im Browser mit Empfänger, Betreff und Text. Excel und PDF hängt man von Hand an, aus dem Ordner `daten` bzw. `daten\Protokolle`. Gmail im Browser erlaubt keine automatischen Anhänge.
   - Die Empfänger sind auf der Übersicht unter «Weitere Funktionen» oder direkt beim Senden gespeichert.

In der Erfassungsansicht gibt es zwei weitere Knöpfe:
- **Rundgang bearbeiten**: führt zurück zur Startmaske, um Art, Periode, Datum oder Kürzel zu korrigieren. Die erfassten Werte bleiben erhalten.
- **Rundgang verwerfen**: löscht den Rundgang mit allen erfassten Werten, nach einer Bestätigung.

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

## 5. Auswertung
Übersicht → **Auswertung**. Die Auswertung läuft auf dem Tablet und genauso im Browser am PC (dort das Excel einlesen).
- **Ansicht**: Wasser nach Quelle, Beckenwasser nach Kreislauf, Netzwasser nach Hausanschluss, Verbrauch ohne eigenen Zähler, Wärme, Strom, Solar, Winter-Kontrolle (Leck-Suche) oder Freie Auswahl.
- **Zeitraum**: Saison (1.3.–31.10.), Kalenderjahr, letzte 3/6/12 Monate oder frei von–bis.
- **Auflösung**: Halbmonat, Monat oder Jahr. **Kennzahl**: Verbrauch, Verbrauch pro Tag oder Zählerstand.
- Der Verbrauch zwischen zwei Ablesungen wird gleichmässig auf die Tage verteilt. Daraus entstehen Monats- und Halbmonatswerte, auch wenn nicht genau am 15. oder am Monatsende abgelesen wurde. Bedeutung der Zeichen in der Tabelle:
  - ≈ anteilig verteilt
  - \* Zeitraum nicht vollständig abgedeckt
  - – keine Daten
- **Wärme und Strom** zeigen die Zähler einzeln und ohne Total. Noch ist nicht geklärt, welche Zähler Unterzähler sind (Lücke).
- **Abhängigkeiten** aus den Wasserschemas stehen als berechnete Zeilen im Block «Auswertung» der Konfig (IDs AW-…, AE-…, AS-…). Sie lassen sich im Excel anpassen.
- Export: Tabelle als CSV, Diagramm als Bild.

## 6. Die Excel-Datei pflegen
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

## 7. Neue Version der App
Geänderte Dateien hochladen und in `sw.js` die Zeile `const CACHE = 'zaehlererfassung-v…'` hochzählen. Die Geräte laden die neue Version beim nächsten Öffnen mit Verbindung.

Bibliotheken im Ordner `lib`: SheetJS 0.18.5 (Apache-2.0), jsPDF 2.5.2, jspdf-autotable 3.8.4 und Chart.js 4.4.7 (MIT).
