#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
last_ned_bilde_fra_excel.py

Les eit Excel- eller CSV-ark med kolonnene:
- "Lokalt filnamn" (utan filending)
- "Permanent bildeid" (URL til bildet)

Scriptet lastar ned kvart bilde og lagrar det på disk med namnet frå "Lokalt filnamn"
+ korrekt filtype basert på MIME-type eller URL.

Bruk:
  python last_ned_bilde_fra_excel.py --input data.xlsx --ark "Ark1" --utdir ./bilder

Krev:
  pip install pandas requests openpyxl tqdm

(For CSV treng du ikkje openpyxl.)
"""
from __future__ import annotations

import argparse
import csv
import re
import sys
import time
from pathlib import Path
from typing import Optional
from urllib.parse import urlparse

import mimetypes
import pandas as pd
import requests
from requests.adapters import HTTPAdapter, Retry

try:
    from tqdm import tqdm  # type: ignore
except Exception:
    tqdm = None  # Fallback viss tqdm ikkje er installert

# Kjende bilde-MIME-typar → filending
MIME_TO_EXT = {
    "image/jpeg": ".jpg",
    "image/jpg": ".jpg",
    "image/png": ".png",
    "image/gif": ".gif",
    "image/webp": ".webp",
    "image/svg+xml": ".svg",
    "image/tiff": ".tif",
    "image/bmp": ".bmp",
    "image/x-ms-bmp": ".bmp",
    "image/heic": ".heic",
    "image/heif": ".heif",
    "image/avif": ".avif",
}


def make_session(timeout: int = 30, retries: int = 3, backoff: float = 0.5) -> requests.Session:
    """Lag ein requests-session med retry."""
    sess = requests.Session()
    retry = Retry(
        total=retries,
        read=retries,
        connect=retries,
        backoff_factor=backoff,
        status_forcelist=(500, 502, 503, 504),
        allowed_methods=frozenset(["HEAD", "GET"]),
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry)
    sess.mount("http://", adapter)
    sess.mount("https://", adapter)
    sess.request = _wrap_request_with_timeout(sess.request, timeout=timeout)  # type: ignore
    return sess


def _wrap_request_with_timeout(request_func, timeout: int):
    def wrapped(method, url, **kwargs):
        kwargs.setdefault("timeout", timeout)
        return request_func(method, url, **kwargs)
    return wrapped


def sanitize_filename(name: str) -> str:
    """Gjer filnamn trygge på tvers av OS og fjern whitespace i endar."""
    name = name.strip()
    # Erstatt ulovlege teikn med underscore
    name = re.sub(r'[<>:"/\\|?*\x00-\x1F]', "_", name)
    # Komprimer fleire underscore
    name = re.sub(r"_+", "_", name)
    # Hindre tomt namn
    return name or "fil"
    

def ensure_unique_path(path: Path) -> Path:
    """Legg til løpenummer dersom fila finst frå før."""
    if not path.exists():
        return path
    stem = path.stem
    suffix = path.suffix
    parent = path.parent
    i = 1
    while True:
        candidate = parent / f"{stem}_{i}{suffix}"
        if not candidate.exists():
            return candidate
        i += 1


def guess_extension_from_headers_or_url(content_type: Optional[str], url: str) -> str:
    """Finn ei fornuftig filending frå Content-Type eller URL."""
    if content_type:
        ct = content_type.split(";")[0].strip().lower()
        if ct in MIME_TO_EXT:
            return MIME_TO_EXT[ct]
        # Prøv generisk gjetting
        ext = mimetypes.guess_extension(ct) or ""
        if ext:
            return ext

    # Prøv frå URL-path
    parsed = urlparse(url)
    url_ext = Path(parsed.path).suffix
    if url_ext and len(url_ext) <= 6:
        return url_ext

    # Siste utveg: om det ser ut som bilete, default til .jpg, elles .bin
    if content_type and content_type.lower().startswith("image/"):
        return ".jpg"
    return ".bin"


def read_table(input_path: Path, sheet: Optional[str]) -> pd.DataFrame:
    """Les Excel (xlsx/xls) eller CSV. Returnerer DataFrame."""
    lower = input_path.suffix.lower()
    if lower in {".xlsx", ".xlsm", ".xltx", ".xltm", ".xls"}:
        return pd.read_excel(input_path, sheet_name=sheet or 0)
    elif lower in {".csv", ".tsv"}:
        sep = "," if lower == ".csv" else "\t"
        return pd.read_csv(input_path, sep=sep)
    else:
        raise ValueError(f"Ukjend filtype '{input_path.suffix}'. Bruk Excel (.xlsx) eller CSV/TSV.")


def save_stream_to_file(resp: requests.Response, out_path: Path, chunk_size: int = 1024 * 256) -> None:
    """Lagre responsen i chunkar til fil."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with open(out_path, "wb") as f:
        for chunk in resp.iter_content(chunk_size=chunk_size):
            if chunk:  # filter out keep-alive chunks
                f.write(chunk)


def download_one(session: requests.Session, url: str, base_name: str, outdir: Path, timeout: int = 30) -> dict:
    """Last ned eitt bilete og returner info-dict med status."""
    info = {
        "url": url,
        "base_name": base_name,
        "status": "ok",
        "path": "",
        "reason": "",
    }
    try:
        # HEAD fyrst for å sjå content-type (ikkje alle støttar HEAD)
        content_type = None
        try:
            h = session.head(url, allow_redirects=True)
            if h.ok:
                content_type = h.headers.get("Content-Type", "")
        except Exception:
            pass  # Vi prøver GET uansett

        # GET sjølve innhaldet
        with session.get(url, stream=True) as r:
            if not r.ok:
                info["status"] = "http_error"
                info["reason"] = f"HTTP {r.status_code}"
                return info

            # Prioriter Content-Type frå GET
            ct = r.headers.get("Content-Type") or content_type or ""
            ext = guess_extension_from_headers_or_url(ct, url)

            safe_base = sanitize_filename(base_name)
            dest = outdir / f"{safe_base}{ext}"
            dest = ensure_unique_path(dest)

            save_stream_to_file(r, dest)
            info["path"] = str(dest)
            return info

    except requests.exceptions.RequestException as e:
        info["status"] = "request_error"
        info["reason"] = str(e)
        return info
    except Exception as e:
        info["status"] = "error"
        info["reason"] = str(e)
        return info


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description="Last ned bilete frå Excel/CSV med URL-ar.")
    p.add_argument("--input", required=True, type=Path, help="Sti til Excel/CSV med kolonnene 'Lokalt filnamn' og 'Permanent bildeid'.")
    p.add_argument("--ark", default=None, help="Namn på Excel-ark/Sheet (berre for Excel). Standard: første ark.")
    p.add_argument("--utdir", default="ut_bilder", type=Path, help="Katalog for lagring (standard: ./ut_bilder).")
    p.add_argument("--kol_namn", default="Lokalt filnamn", help="Kolonnenamn for lokale filnamn (standard: 'Lokalt filnamn').")
    p.add_argument("--kol_url", default="Permanent bildeid", help="Kolonnenamn for bilde-URL (standard: 'Permanent bildeid').")
    p.add_argument("--timeout", default=30, type=int, help="Timeout pr. forespørsel i sekund (standard: 30).")
    p.add_argument("--retries", default=3, type=int, help="Talet på forsøk ved nettfeil (standard: 3).")
    p.add_argument("--backoff", default=0.5, type=float, help="Backoff-faktor mellom forsøk (standard: 0.5).")
    p.add_argument("--delays", default=0.0, type=float, help="Valfri pause (sekund) mellom nedlastingar.")
    p.add_argument("--feillogg", default="feil.csv", type=Path, help="Skriv mislykka rader til denne CSV-en (standard: feil.csv).")
    args = p.parse_args(argv)

    try:
        df = read_table(args.input, args.ark)
    except Exception as e:
        print(f"Kunne ikkje lese '{args.input}': {e}", file=sys.stderr)
        return 2

    for col in (args.kol_namn, args.kol_url):
        if col not in df.columns:
            print(f"Manglar kolonne '{col}'. Fann: {list(df.columns)}", file=sys.stderr)
            return 2

    session = make_session(timeout=args.timeout, retries=args.retries, backoff=args.backoff)
    outdir: Path = args.utdir
    outdir.mkdir(parents=True, exist_ok=True)

    rows = df[[args.kol_namn, args.kol_url]].fillna("")
    total = len(rows)

    progress = (tqdm(total=total, unit="bilete") if tqdm is not None else None)

    failures = []
    for _, row in rows.iterrows():
        base_name = str(row[args.kol_namn]).strip()
        url = str(row[args.kol_url]).strip()

        if not base_name or not url or not url.lower().startswith(("http://", "https://")):
            failures.append({"url": url, "base_name": base_name, "status": "skipped", "reason": "ugyldig namn eller URL"})
            if progress: progress.update(1)
            if args.delays: time.sleep(args.delays)
            continue

        info = download_one(session, url, base_name, outdir=outdir, timeout=args.timeout)
        if info["status"] != "ok":
            failures.append(info)
        if progress: progress.update(1)
        if args.delays: time.sleep(args.delays)

    if progress: progress.close()

    # Skriv feillogg om naudsynt
    if failures:
        with open(args.feillogg, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=["url", "base_name", "status", "reason", "path"])
            writer.writeheader()
            for item in failures:
                writer.writerow(item)
        print(f"{len(failures)} rader feila eller vart hoppa over. Sjå: {args.feillogg}")
    else:
        print("Alle nedlastingar fullførte utan feil.")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
