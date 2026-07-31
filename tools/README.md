# Bilder verlustfrei aus Google Slides ins Repo holen

Kurzfassung: **Präsentation als `.pptx` herunterladen und entpacken.** Ein `.pptx`
ist ein ZIP-Archiv; die Bilder liegen darin unter `ppt/media/` genau so, wie sie
ursprünglich in die Präsentation hochgeladen wurden — gleiche Auflösung, gleiche
Kompression, gleiche Bytes. Es gibt keinen besseren Weg, weil das die
Originaldateien selbst sind.

## Ablauf

**1. Export aus Google Slides**

In der Präsentation: `Datei` → `Herunterladen` → `Microsoft PowerPoint (.pptx)`

**2. Bilder extrahieren**

```bash
python3 tools/extract_slides_images.py ~/Downloads/praesentation.pptx --out images/
```

Nützliche Optionen:

| Option | Wirkung |
| --- | --- |
| `--out ORDNER` | Zielordner (Standard: `./images`) |
| `--min-bytes 5000` | Winzige Spacer-/Trenn-Pixel überspringen |
| `--dry-run` | Nur anzeigen, was passieren würde |
| `--clean` | Zielordner vorher leeren |

**3. Ergebnis prüfen und committen**

```bash
git add images/ && git commit -m "Bilder aus GreenFusion-Präsentation ergänzt"
```

## Was das Skript macht

- Kopiert die Bild-Bytes **1:1** aus dem Archiv — kein Re-Encoding, kein
  Skalieren, kein Neu-Komprimieren.
- Benennt jede Datei nach der Folie, auf der sie zuerst vorkommt:
  `slide007-01.png`, `slide007-02.jpg`, … Die Stellenzahl richtet sich nach der
  höchsten Foliennummer des Decks, damit die Dateien im Finder in der richtigen
  Reihenfolge stehen (sonst landet `slide100` zwischen `slide10` und `slide11`).
- Entfernt Duplikate über SHA-256. Ein Logo, das auf 30 Folien liegt, landet
  einmal im Ordner; das Manifest führt alle Fundstellen auf.
- Legt Bilder aus Folien-Layouts, Mastern und Notizen sowie nicht referenzierte
  Altbestände nach `_other/`, damit der Hauptordner nur Folieninhalte enthält.
- Schreibt `MANIFEST.csv` mit Zuordnung Datei → Originalpfad → Größe → Folien.

## Wichtige Einschränkung: SVG

Google Slides speichert hochgeladene SVGs intern als **rasterisiertes PNG**. Im
`.pptx`-Export kommt dann PNG heraus, nicht das SVG. Für die Icons und Logos in
diesem Repo heißt das: **Vektor-Originale nicht aus der Präsentation ziehen**,
sondern beim Ersteller bzw. aus Figma/Illustrator holen. Fotos, Screenshots und
Diagramme sind vom Export dagegen nicht betroffen.

## Wege, die Qualität kosten (nicht benutzen)

- **Screenshot der Folie** — auf Bildschirmauflösung reduziert, neu komprimiert.
- **Rechtsklick auf ein Bild im Web-Editor** — liefert die skalierte
  Anzeige-Version, nicht das Original.
- **Export als PNG/JPEG pro Folie** (`Datei` → `Herunterladen` → `PNG`) —
  rendert die ganze Folie auf ca. 1600 px Breite und komprimiert neu.
- **Export als PDF und Bilder extrahieren** — funktioniert, aber Google baut
  dabei Transparenz und Farbräume um. Der `.pptx`-Weg ist sauberer.
