#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
lag_word_med_bilde.py — oppdatert versjon med Personinfo

Funksjon:
- Lesar Excel-fila "Kjelder.xlsx" (ark "Sheet1" som standard)
- Brukar kolonnene:
    * Kjelde                → heading nivå 2 (tittel)
    * Lokalt filnamn        → finn bildefila (utan ending)
    * Permanent bilde id     (merk mellomrom etter id)
    * Visningslenke
    * Permanent bildeid
    * Personinfo            → ekstra linje "Folketelling: <lenke>" (klikkbar) når verdi finst
- Etter kvart bilete kjem éin paragraf med inntil fire linjer (myke linjeskift):
    Permanent bilde-ID: <verdi frå "Permanent bilde id ">
    Brukslenke for sidevisning: <Visningslenke>      (klikkbar)
    Permanent bildelenke: <Permanent bildeid>        (klikkbar)
    Folketelling: <Personinfo>                       (klikkbar, berre viss verdi finst)
"""

import argparse
import re
from pathlib import Path
from typing import Optional, Dict
import pandas as pd
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_BREAK
from docx.opc.constants import RELATIONSHIP_TYPE as RT

# kolonnenamn
KOL_TITTEL = "Kjelde"
KOL_BASE   = "Lokalt filnamn"
KOL_L1     = "Permanent bilde id "   # merk: mellomrom på slutten
KOL_L2     = "Visningslenke"
KOL_L3     = "Permanent bildeid"
KOL_L4     = "Personinfo"            # ny

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".gif", ".webp", ".tif", ".tiff", ".bmp", ".svg", ".heic", ".heif", ".avif"}


def sanitize_filename(name: str) -> str:
    name = name.strip()
    name = re.sub(r'[<>:"/\\|?*\x00-\x1F]', "_", name)
    return name or "fil"


def read_table(input_path: Path, sheet: Optional[str]) -> pd.DataFrame:
    if input_path.suffix.lower() in {".xlsx", ".xlsm", ".xls"}:
        return pd.read_excel(input_path, sheet_name=sheet or 0)
    elif input_path.suffix.lower() in {".csv", ".tsv"}:
        return pd.read_csv(input_path, sep="," if input_path.suffix.lower() == ".csv" else "\t")
    else:
        raise ValueError("Ukjent filtype – bruk Excel eller CSV.")


def index_images_by_stem(img_dir: Path) -> Dict[str, Path]:
    mapping = {}
    for p in img_dir.rglob("*"):
        if p.is_file() and p.suffix.lower() in IMAGE_EXTS:
            mapping[p.stem] = p
    return mapping


def add_hyperlink(paragraph, url: str, text: Optional[str] = None):
    """Legg inn klikkbar lenke i paragraph og tving blå/understreking."""
    if not url:
        return
    text = text or url
    part = paragraph.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")

    # Stil = Hyperlink (dersom dokumentet har stilen)
    rStyle = OxmlElement("w:rStyle")
    rStyle.set(qn("w:val"), "Hyperlink")
    rPr.append(rStyle)

    # Understrek
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)

    # Farge: blå (#0000FF)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0000FF")
    rPr.append(color)

    new_run.append(rPr)

    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    new_run.append(t)

    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_label_value_block(doc: Document, items):
    """Lag eitt avsnitt med fleire linjer, med mjukt linjeskift (shift+enter)."""
    lines = [(l, v, link) for (l, v, link) in items if str(v).strip()]
    if not lines:
        return
    p = doc.add_paragraph()
    for i, (label, value, link) in enumerate(lines):
        p.add_run(f"{label}: ")
        if link and str(value).strip().lower().startswith(("http://", "https://")):
            add_hyperlink(p, value.strip(), value.strip())
        else:
            p.add_run(str(value).strip())
        if i < len(lines) - 1:
            p.add_run().add_break(WD_BREAK.LINE)


def fit_image_width(document: Document):
    section = document.sections[-1]
    return section.page_width - section.left_margin - section.right_margin


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", default="Kjelder.xlsx", type=Path)
    parser.add_argument("--ark", default="Sheet1")
    parser.add_argument("--bildekatalog", required=True, type=Path)
    parser.add_argument("--utdocx", default="rapport.docx", type=Path)
    args = parser.parse_args()

    df = read_table(args.input, args.ark)
    img_index = index_images_by_stem(args.bildekatalog)
    doc = Document()
    doc.add_heading("Bilderapport", level=1)
    max_width = fit_image_width(doc)

    def getval(row, col):
        return str(row[col]).strip() if col in df.columns and not pd.isna(row[col]) else ""

    for _, row in df.iterrows():
        base = sanitize_filename(getval(row, KOL_BASE))
        if not base:
            continue

        tittel = getval(row, KOL_TITTEL)
        if tittel:
            doc.add_heading(tittel, level=2)

        img = img_index.get(base)
        if img and img.exists():
            doc.add_picture(str(img), width=max_width)
        else:
            doc.add_paragraph(f"[Mangler bilde] {base}")

        v1 = getval(row, KOL_L1)  # Permanent bilde id 
        v2 = getval(row, KOL_L2)  # Visningslenke
        v3 = getval(row, KOL_L3)  # Permanent bildeid
        v4 = getval(row, KOL_L4)  # Personinfo (valfri)

        items = [
            ("Permanent bilde-ID", v1, False),
            ("Brukslenke for sidevisning", v2, True),
            ("Permanent bildelenke", v3, True),
        ]
        # legg til Folketelling dersom Personinfo har verdi
        if v4:
            items.append(("Folketelling", v4, True))

        add_label_value_block(doc, items)

        doc.add_paragraph()  # liten luft mellom postar

    doc.save(args.utdocx)
    print(f"Lagra Word-dokument: {args.utdocx}")


if __name__ == "__main__":
    main()
