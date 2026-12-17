# Tatort-Folgen auf einen Blick

Ein unabhängiges Fanprojekt 2026

Welche Tatort-Folgen haben besonders gute IMDb-Bewertungen? Wer führte Regie, welches Team ermittelte – und in welcher Stadt? Dieses kleine Fanprojekt sammelt die Informationen zu den Tatort-Folgen in einer durchsuch- und filterbaren Excel-Tabelle.

## Was ist das?

Der Scraper liest die Folgenliste aus der deutschsprachigen Wikipedia ein, gleicht Titel und Jahr mit den IMDb-Datensätzen ab und ergänzt – sofern verfügbar – IMDb-Bewertung und Link zum IMDb-Eintrag. Daraus entsteht eine formatierte Excel-Datei, die sich mit Microsoft Excel oder LibreOffice Calc öffnen lässt.

Enthaltene Spalten:

- Folgenummer, Jahr und Titel
- Regisseur und Ermittler/Kommissare
- Stadt bzw. Schauplatz
- IMDb-Bewertung
- Link zum IMDb-Eintrag, sofern ein Treffer gefunden wurde

Die Tabelle hat aktivierte Spaltenfilter und eine fixierte Kopfzeile. So kannst du zum Beispiel nach einem Kommissar, einer Regieperson oder einer Stadt filtern und die IMDb-Wertung sortieren, um mögliche Perlen aufzuspüren. Für eigene Gruppierungen kannst du die gefilterten Daten in Excel oder Calc weiterverarbeiten.

## Installation

Voraussetzung ist **Python 3.10 oder neuer**.

1. Repository herunterladen oder klonen und in den Projektordner wechseln.
2. (Empfohlen) Eine virtuelle Umgebung anlegen und aktivieren:

   **Linux/macOS**

   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   ```

   **Windows (PowerShell)**

   ```powershell
   py -m venv .venv
   .venv\Scripts\Activate.ps1
   ```

3. Abhängigkeiten installieren:

   ```bash
   python -m pip install -r requirements.txt
   ```

## Nutzung

Im Projektordner ausführen:

```bash
python tatort-scraper.py
```

Beim ersten Lauf lädt das Skript die benötigten IMDb-Datensätze herunter. Sie werden im Ordner `imdb_cache/` zwischengespeichert und bei späteren Läufen wiederverwendet. Eine Internetverbindung wird außerdem benötigt, um die aktuelle Folgenliste von Wikipedia abzurufen.

Die fertige Datei wird im Projektordner als **`tatort_komplett_mit_imdb_links.xlsx`** gespeichert. Existiert dort bereits eine Datei mit diesem Namen, wird sie beim nächsten Lauf überschrieben. Öffne die Datei in Excel oder LibreOffice Calc und nutze die Filterpfeile in der Kopfzeile, um etwa nach Team oder Regie zu filtern. Sortiere die Spalte „imdb_wertung“ für eine persönliche Bestenliste.

## Hinweise zu den Daten

- Die Daten stammen aus der [Wikipedia-Liste der Tatort-Folgen](https://de.wikipedia.org/wiki/Liste_der_Tatort-Folgen) und den frei herunterladbaren [IMDb-Datensätzen](https://datasets.imdbws.com/).
- IMDb-Bewertungen und Treffer können fehlen. Der Abgleich erfolgt automatisiert anhand von Titel und Jahr; einzelne Zuordnungen oder Angaben können daher unvollständig oder falsch sein.
- Die IMDb-Datensätze werden lokal zwischengespeichert. Um sie neu herunterzuladen, entferne die betreffenden Dateien aus `imdb_cache/` und starte das Skript erneut.
- Das Projekt verlinkt auf IMDb-Einträge, stellt aber selbst keine Folgen oder Streams bereit.

## Datenquellen und Nutzungsrechte

Dieses Projekt ist ein unabhängiges Fanprojekt und steht in keiner Verbindung zu ARD, IMDb oder Wikipedia. Bitte beachte die jeweiligen Nutzungsbedingungen und Lizenzhinweise der verwendeten Quellen. Der eigene Quellcode steht unter der [MIT-Lizenz](LICENSE); sie gilt nicht automatisch für Inhalte oder Datensätze Dritter.

## Mitmachen

Fehler bei einer Folge entdeckt oder eine Idee für das Projekt? Eröffne gern ein Issue oder schlage eine Änderung per Pull Request vor.