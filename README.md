# Datasheet Extractor

Extrahiert aus Elektronik-Datenblättern:

- Absolute Maximum Ratings
- DC Electrical Characteristics mit getrennten MIN-, TYP- und MAX-Werten
- Einheiten als eigene, normalisierte Felder
- Quellenangaben pro Datensatz (Seite, Tabelle, Zeile)
- Qualitätswarnungen statt stiller Zuordnung bei erkannten Unstimmigkeiten

## Einrichtung

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

## Verwendung

Ein einzelnes PDF:

```bash
.venv/bin/python datasheet_extractor.py data/MAX14821.pdf
```

Alle PDFs direkt in einem Verzeichnis:

```bash
.venv/bin/python datasheet_extractor.py data
```

Nur Excel:

```bash
.venv/bin/python datasheet_extractor.py data/MAX14821.pdf --format xlsx
```

JSON und Excel:

```bash
.venv/bin/python datasheet_extractor.py data/MAX14821.pdf --format both
```

Alternativ ist `--xlsx` eine Kurzform für `--format both`.

Die Ausgabe wird atomar neben dem PDF mit demselben Dateinamen geschrieben,
zum Beispiel `data/MAX14821.json` und `data/MAX14821.xlsx`. Verwendet wird das
moderne Excel-Format `.xlsx`; das alte binäre `.xls`-Format wird nicht erzeugt.
Die Excel-Datei enthält die Tabellenblätter `Summary`, `Absolute Maximum` und
`DC Characteristics`. Das Log liegt unter `logs/datasheet_extractor.log`.
Die bestehende Log-Datei wird bei jedem Programmstart geleert.
Warnungen und Fehler werden zusätzlich einzeln mit Fehlercode, Abschnitt,
PDF-Seite und vollständiger Erklärung protokolliert.

## Verlässlichkeit

Der Parser nutzt die tatsächlichen PDF-Koordinaten, um Werte den Spalten
`MIN`, `TYP` und `MAX` zuzuordnen. Rohwerte und Seitenreferenzen bleiben im
JSON erhalten. Bei gescannten PDFs ohne Textschicht wird ein Fehlerstatus
ausgegeben; solche Dateien müssen vorab per OCR aufbereitet werden.
