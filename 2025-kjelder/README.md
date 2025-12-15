# 2025 – Kjeldeoversikt og skript

Dette kataloget inneheld kjelder og hjelpeskript knytt til prosjektet. Kjelder ligg samla i `kjelder.xlsx`.

## Innhald
- `kjelder.xlsx`: Oversikt over kjelder
- `last_ned_bilde_fra_excel.py`: Lastar ned bilete basert på Excel-oversikta
- `lag_word_med_bilde.py`: Lagar Word-dokument som inkluderer nedlasta bilete

## Last ned avhengnader
Installer systempakkar for Python-biblioteka som vert brukte av skripta.

```bash
sudo apt install python3-pandas python3-requests python3-openpyxl python3-tqdm python3-docx
```

## Last ned bilete frå Excel
Les frå `kjelder.xlsx` og lastar bilete til `./bilder`.

```bash
python3 last_ned_bilde_fra_excel.py --input kjelder.xlsx --utdir ./bilder
```

## Lag Word-dokument med bilete
Bruk dei nedlasta bileta og Excel-arket til å lage ei rapportfil (`rapport.docx`).

```bash
python3 lag_word_med_bilde.py \
  --input kjelder.xlsx \
  --ark Sheet1 \
  --bildekatalog ./bilder \
  --utdocx ./rapport.docx
```

## Notat
- Sørg for at `--ark` samsvarar med arknamnet i Excel-fila.
- Køyr biletnedlasting først, deretter generering av dokument.
