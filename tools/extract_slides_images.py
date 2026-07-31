#!/usr/bin/env python3
"""Extrahiert alle Bilder verlustfrei aus einer .pptx (Google-Slides-Export).

Ein .pptx ist ein ZIP-Archiv. Die eingebetteten Bilder liegen dort unter
`ppt/media/` und zwar exakt in der Form, in der sie ursprünglich in die
Präsentation hochgeladen wurden. Dieses Skript kopiert diese Bytes 1:1 heraus
- es wird nichts neu encodiert, nichts skaliert, nichts komprimiert. Die
extrahierten Dateien sind byte-identisch zu den Originalen.

Zusätzlich wird ausgewertet, auf welcher Folie ein Bild verwendet wird
(über die Beziehungsdateien `ppt/slides/_rels/slideN.xml.rels`), damit die
Dateien sprechend benannt werden können. Identische Bilder werden über ihren
SHA-256 dedupliziert.

Benutzung:
    python3 tools/extract_slides_images.py praesentation.pptx
    python3 tools/extract_slides_images.py praesentation.pptx --out images/
    python3 tools/extract_slides_images.py praesentation.pptx --min-bytes 5000
    python3 tools/extract_slides_images.py praesentation.pptx --dry-run
"""

from __future__ import annotations

import argparse
import hashlib
import posixpath
import re
import shutil
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from pathlib import Path

RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

# Rastergrafiken und Vektor-/Metaformate, die PowerPoint einbetten kann.
IMAGE_SUFFIXES = {
    ".png", ".jpg", ".jpeg", ".jpe", ".gif", ".bmp", ".tif", ".tiff",
    ".webp", ".svg", ".emf", ".wmf", ".ico", ".heic", ".avif",
}

# Formate, die verlustfreie Vektoren *waren*, aber beim Google-Export
# haeufig rasterisiert werden - dazu warnen wir am Ende.
VECTOR_SUFFIXES = {".svg", ".emf", ".wmf"}


def slide_sort_key(name: str) -> tuple[int, str]:
    """Sortiert slide2.xml vor slide10.xml (numerisch, nicht lexikografisch)."""
    match = re.search(r"(\d+)", name)
    return (int(match.group(1)) if match else 0, name)


def pad_trailing(name: str, width: int) -> str:
    """"slide7" -> "slide007". Sorgt fuer korrekte alphabetische Sortierung."""
    return re.sub(r"(\d+)$", lambda m: m.group(1).zfill(width), name)


def number_width(rels: list[str]) -> int:
    """Stellenzahl aus der hoechsten vorkommenden Nummer ableiten.

    Decks mit mehr als 99 Folien sind normal; ohne diese Anpassung wuerde
    slide100 zwischen slide10 und slide11 einsortiert.
    """
    numbers = [int(n) for rel in rels for n in re.findall(r"\d+", Path(rel).name)]
    return max(2, len(str(max(numbers)))) if numbers else 2


def parse_media_usage(archive: zipfile.ZipFile) -> dict[str, list[str]]:
    """Ordnet jeden Medien-Pfad den Folien/Layouts zu, die ihn referenzieren.

    Rueckgabe: {"ppt/media/image3.png": ["slide007", "layout:slideLayout002"], ...}
    """
    usage: dict[str, list[str]] = defaultdict(list)
    rels = [n for n in archive.namelist() if n.endswith(".xml.rels")]
    width = number_width(rels)

    for rel_path in sorted(rels, key=slide_sort_key):
        part_dir = posixpath.dirname(posixpath.dirname(rel_path))  # z.B. ppt/slides
        owner = Path(rel_path).name[: -len(".xml.rels")]           # z.B. slide7
        padded = pad_trailing(owner, width)

        if "/slides/" in rel_path + "/":
            label = padded
        elif "slideLayout" in owner:
            label = f"layout:{padded}"
        elif "slideMaster" in owner:
            label = f"master:{padded}"
        elif "notesSlide" in owner:
            label = f"notes:{padded}"
        else:
            label = padded

        try:
            root = ET.fromstring(archive.read(rel_path))
        except ET.ParseError:
            continue

        for rel in root.findall(f"{{{RELS_NS}}}Relationship"):
            if rel.get("Type") != IMAGE_REL:
                continue
            if rel.get("TargetMode") == "External":
                continue  # verlinktes Bild, liegt nicht im Archiv
            target = rel.get("Target") or ""
            media_path = posixpath.normpath(posixpath.join(part_dir, target))
            if label not in usage[media_path]:
                usage[media_path].append(label)

    return usage


def collect_media(archive: zipfile.ZipFile) -> list[zipfile.ZipInfo]:
    return [
        info
        for info in archive.infolist()
        if not info.is_dir()
        and info.filename.startswith("ppt/media/")
        and Path(info.filename).suffix.lower() in IMAGE_SUFFIXES
    ]


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Extrahiert Bilder verlustfrei aus einer .pptx-Datei.",
    )
    parser.add_argument("pptx", type=Path, help="Pfad zur .pptx-Datei")
    parser.add_argument(
        "--out", type=Path, default=Path("images"),
        help="Zielordner (Standard: ./images)",
    )
    parser.add_argument(
        "--min-bytes", type=int, default=0,
        help="Bilder kleiner als N Bytes ueberspringen (z.B. 5000 gegen Spacer-Pixel)",
    )
    parser.add_argument(
        "--dry-run", action="store_true",
        help="Nur anzeigen, was passieren wuerde - nichts schreiben",
    )
    parser.add_argument(
        "--clean", action="store_true",
        help="Zielordner vorher loeschen",
    )
    args = parser.parse_args()

    if not args.pptx.is_file():
        print(f"Fehler: {args.pptx} nicht gefunden.", file=sys.stderr)
        return 1
    if not zipfile.is_zipfile(args.pptx):
        print(
            f"Fehler: {args.pptx} ist kein gueltiges .pptx (ZIP).\n"
            "Aus Google Slides so exportieren: Datei > Herunterladen > "
            "Microsoft PowerPoint (.pptx)",
            file=sys.stderr,
        )
        return 1

    with zipfile.ZipFile(args.pptx) as archive:
        media = collect_media(archive)
        if not media:
            print("Keine Bilder unter ppt/media/ gefunden.", file=sys.stderr)
            return 1

        usage = parse_media_usage(archive)

        # Nach erster Verwendung sortieren, damit die Nummerierung der
        # Foliennreihenfolge folgt.
        def order(info: zipfile.ZipInfo) -> tuple[int, str, str]:
            labels = [l for l in usage.get(info.filename, []) if l.startswith("slide")]
            if labels:
                return (0, min(labels), info.filename)
            return (1, "", info.filename)

        media.sort(key=order)

        if args.clean and args.out.exists() and not args.dry_run:
            shutil.rmtree(args.out)

        seen: dict[str, int] = {}       # sha256 -> Index in `written`
        per_slide_count: dict[str, int] = defaultdict(int)
        written: list[tuple[str, str, int, list[str]]] = []
        duplicates: list[tuple[str, str]] = []
        skipped_small: list[tuple[str, int]] = []
        vector_hits: list[str] = []

        for info in media:
            data = archive.read(info.filename)

            if len(data) < args.min_bytes:
                skipped_small.append((info.filename, len(data)))
                continue

            labels = usage.get(info.filename, [])

            digest = hashlib.sha256(data).hexdigest()
            if digest in seen:
                # Gleiches Bild, anderer Medien-Eintrag: nur die Folien-Info
                # uebernehmen, damit im Manifest jede Verwendung sichtbar bleibt.
                kept_name, kept_source, kept_size, kept_labels = written[seen[digest]]
                for label in labels:
                    if label not in kept_labels:
                        kept_labels.append(label)
                duplicates.append((info.filename, kept_name))
                continue

            slide_labels = [l for l in labels if l.startswith("slide")]
            suffix = Path(info.filename).suffix.lower()
            if suffix == ".jpeg" or suffix == ".jpe":
                suffix = ".jpg"

            if slide_labels:
                base = min(slide_labels)
                subdir = args.out
            else:
                base = (labels[0].replace(":", "-") if labels else "unused")
                subdir = args.out / "_other"

            per_slide_count[base] += 1
            name = f"{base}-{per_slide_count[base]:02d}{suffix}"

            if not args.dry_run:
                subdir.mkdir(parents=True, exist_ok=True)
                (subdir / name).write_bytes(data)

            rel_name = str((subdir / name).relative_to(args.out))
            seen[digest] = len(written)
            written.append((rel_name, info.filename, len(data), list(labels)))
            if suffix in VECTOR_SUFFIXES:
                vector_hits.append(rel_name)

    if not args.dry_run:
        manifest = args.out / "MANIFEST.csv"
        manifest.parent.mkdir(parents=True, exist_ok=True)
        with manifest.open("w", encoding="utf-8") as handle:
            handle.write("datei,quelle_im_pptx,bytes,verwendet_auf\n")
            for name, source, size, labels in written:
                handle.write(f'"{name}","{source}",{size},"{" ".join(labels)}"\n')

    total = sum(size for _, _, size, _ in written)
    verb = "waeren" if args.dry_run else "wurden"
    print(f"{len(written)} Bilder {verb} extrahiert ({total / 1_048_576:.1f} MB) -> {args.out}")
    if duplicates:
        print(f"{len(duplicates)} identische Duplikate uebersprungen (gleicher SHA-256).")
    if skipped_small:
        print(f"{len(skipped_small)} Bilder unter {args.min_bytes} Bytes uebersprungen.")
    if not args.dry_run:
        print(f"Zuordnung Bild -> Folie: {args.out / 'MANIFEST.csv'}")
    if vector_hits:
        print(
            f"\nHinweis: {len(vector_hits)} Vektor-/Metadateien gefunden "
            f"({', '.join(sorted({Path(v).suffix for v in vector_hits}))}). "
            "Die sind verlustfrei skalierbar - gut."
        )
    print(
        "\nWichtig: Bilder, die in Google Slides ursprunglich SVG waren, liegen im "
        "Export meist als PNG vor (Google rasterisiert sie). Fuer echte Vektor-"
        "Originale die Quelldateien beim Ersteller/aus Figma holen, nicht aus Slides."
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
