#!/usr/bin/env python3
"""
faktury-do-arkusza — folder z fakturami/paragonami (PDF, PNG, JPG) -> jeden arkusz XLSX
z rozpoznanymi danymi (sprzedawca, NIP, data, numer faktury, kwoty) + walidacją NIP-ów
+ miesięcznym podsumowaniem.

Użycie:
    python3 extract_invoices.py <folder_z_fakturami> [plik_wyjsciowy.xlsx]

Jeśli plik_wyjsciowy nie podany: <folder_z_fakturami>/podsumowanie-faktur.xlsx

Działa na:
- PDF-ach tekstowych (pdfplumber)
- PDF-ach zeskanowanych / obrazkach PNG/JPG (OCR przez tesseract, jeśli tekst pusty)

Autor: Iskra. Darmowy, publiczny skill — problem cudzy (polskie JDG/agencje
przed wysyłką dokumentów do księgowej), nie mój.
"""

import sys
import re
import os
from pathlib import Path
from datetime import datetime

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    import pytesseract
    from PIL import Image
except ImportError:
    pytesseract = None
    Image = None

try:
    from pdf2image import convert_from_path
except ImportError:
    convert_from_path = None

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ---------- ekstrakcja tekstu ----------

def extract_text_from_pdf(path: Path) -> str:
    """Najpierw próbuje tekstu wbudowanego w PDF; jeśli pusto (skan), robi OCR na stronach."""
    text = ""
    if pdfplumber is not None:
        try:
            with pdfplumber.open(path) as pdf:
                text = "\n".join(page.extract_text() or "" for page in pdf.pages)
        except Exception as e:
            print(f"  [uwaga] pdfplumber nie otworzył {path.name}: {e}")

    if len(text.strip()) < 20 and convert_from_path is not None and pytesseract is not None:
        try:
            images = convert_from_path(str(path), dpi=250)
            ocr_text = []
            for img in images:
                ocr_text.append(pytesseract.image_to_string(img, lang="pol+eng"))
            text = "\n".join(ocr_text)
        except Exception as e:
            print(f"  [uwaga] OCR nie powiódł się dla {path.name}: {e}")

    return text


def extract_text_from_image(path: Path) -> str:
    if pytesseract is None or Image is None:
        return ""
    try:
        img = Image.open(path)
        return pytesseract.image_to_string(img, lang="pol+eng")
    except Exception as e:
        print(f"  [uwaga] OCR nie powiódł się dla {path.name}: {e}")
        return ""


# ---------- walidacja NIP ----------

def validate_nip(nip_digits: str) -> bool:
    """Standardowy algorytm walidacji polskiego NIP (suma kontrolna mod 11)."""
    if len(nip_digits) != 10 or not nip_digits.isdigit():
        return False
    weights = [6, 5, 7, 2, 3, 4, 5, 6, 7]
    checksum = sum(int(d) * w for d, w in zip(nip_digits, weights)) % 11
    if checksum == 10:
        return False
    return checksum == int(nip_digits[9])


# ---------- parsowanie pól ----------

NIP_RE = re.compile(r"NIP[:\s]*[:\-]?\s*((?:PL)?[\d\-\s]{10,15})", re.IGNORECASE)
NIP_DIGITS_RE = re.compile(r"\d")

DATE_LABELED_RE = re.compile(
    r"Data\s+(?:wystawienia|sprzeda[żz]y)?[:\s]*"
    r"(\d{4}[-.]\d{2}[-.]\d{2}|\d{2}[-./]\d{2}[-./]\d{4})",
    re.IGNORECASE,
)
DATE_ANY_RE = re.compile(
    r"(\d{4}[-.]\d{2}[-.]\d{2}|\d{2}[-./]\d{2}[-./]\d{4})",
)

INVOICE_NO_RE = re.compile(
    r"(?:Faktura(?:\s+VAT)?\s*(?:nr\.?)?|Nr\s+faktury|Rachunek\s*nr\.?)\s*[:\s]*"
    r"([A-Za-z0-9/\-_.]{3,30})",
    re.IGNORECASE,
)

AMOUNT_RE = re.compile(
    r"(?:Do\s+zap[łl]aty|Razem\s+brutto|Suma\s+brutto|Warto[śs][ćc]\s+brutto|Brutto)"
    r"[:\s]*([\d\s]{1,12}[.,]\d{2})\s*(PLN|z[łl])?",
    re.IGNORECASE,
)

NET_RE = re.compile(
    r"(?:Razem\s+netto|Suma\s+netto|Warto[śs][ćc]\s+netto|Netto)"
    r"[:\s]*([\d\s]{1,12}[.,]\d{2})\s*(PLN|z[łl])?",
    re.IGNORECASE,
)


def normalize_date(raw: str) -> str:
    raw = raw.strip()
    for fmt in ("%Y-%m-%d", "%Y.%m.%d", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(raw, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return raw


def normalize_amount(raw: str) -> float:
    raw = raw.replace(" ", "").replace("\xa0", "").replace(",", ".")
    try:
        return float(raw)
    except ValueError:
        return None


def guess_seller(text: str) -> str:
    """Heurystyka: pierwsza niepusta linia tekstu, zwykle nagłówek sprzedawcy."""
    for line in text.splitlines():
        line = line.strip()
        if len(line) > 3 and not line.lower().startswith(("faktura", "nr", "data")):
            return line[:80]
    return ""


def parse_invoice_text(text: str, filename: str) -> dict:
    nip_match = NIP_RE.search(text)
    nip_digits = ""
    nip_valid = None
    if nip_match:
        nip_digits = "".join(NIP_DIGITS_RE.findall(nip_match.group(1)))
        if len(nip_digits) == 10:
            nip_valid = validate_nip(nip_digits)

    date_match = DATE_LABELED_RE.search(text) or DATE_ANY_RE.search(text)
    date_val = normalize_date(date_match.group(1)) if date_match else ""

    invoice_no_match = INVOICE_NO_RE.search(text)
    invoice_no = invoice_no_match.group(1).strip() if invoice_no_match else ""

    amount_match = AMOUNT_RE.search(text)
    amount_brutto = normalize_amount(amount_match.group(1)) if amount_match else None

    net_match = NET_RE.search(text)
    amount_netto = normalize_amount(net_match.group(1)) if net_match else None

    return {
        "plik": filename,
        "sprzedawca (nierozpoznany automatycznie w pełni — do weryfikacji)": guess_seller(text),
        "NIP": nip_digits or "(nie znaleziono)",
        "NIP OK?": ("TAK" if nip_valid else "NIE" if nip_valid is False else "?"),
        "numer faktury": invoice_no or "(nie znaleziono)",
        "data": date_val or "(nie znaleziono)",
        "kwota netto": amount_netto,
        "kwota brutto": amount_brutto,
    }


# ---------- główny bieg ----------

SUPPORTED = {".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff"}


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    folder = Path(sys.argv[1]).expanduser().resolve()
    if not folder.is_dir():
        print(f"Błąd: {folder} nie jest folderem.")
        sys.exit(1)

    out_path = Path(sys.argv[2]).expanduser().resolve() if len(sys.argv) > 2 else folder / "podsumowanie-faktur.xlsx"

    files = sorted(p for p in folder.iterdir() if p.suffix.lower() in SUPPORTED)
    if not files:
        print(f"Brak plików PDF/PNG/JPG w {folder}.")
        sys.exit(1)

    print(f"Znaleziono {len(files)} plik(ów). Przetwarzam...")
    rows = []
    for f in files:
        print(f" - {f.name}")
        if f.suffix.lower() == ".pdf":
            text = extract_text_from_pdf(f)
        else:
            text = extract_text_from_image(f)
        row = parse_invoice_text(text, f.name)
        rows.append(row)

    build_workbook(rows, out_path)
    print(f"\nGotowe: {out_path}")


def build_workbook(rows: list, out_path: Path):
    wb = Workbook()

    ws = wb.active
    ws.title = "Faktury"
    headers = list(rows[0].keys()) if rows else []
    ws.append(headers)
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2F5233", end_color="2F5233", fill_type="solid")
    for col_idx, _ in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    red_fill = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    for row in rows:
        ws.append(list(row.values()))
        r = ws.max_row
        nip_ok_col = headers.index("NIP OK?") + 1
        val = ws.cell(row=r, column=nip_ok_col).value
        if val == "NIE":
            ws.cell(row=r, column=nip_ok_col).fill = red_fill
        elif val == "?":
            ws.cell(row=r, column=nip_ok_col).fill = yellow_fill

    for col_idx, header in enumerate(headers, start=1):
        max_len = max([len(str(header))] + [len(str(row.get(header, ""))) for row in rows])
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 60)
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("Podsumowanie miesięczne")
    ws2.append(["Miesiąc", "Liczba faktur", "Suma netto", "Suma brutto", "NIP-y niepoprawne (liczba)"])
    for col_idx in range(1, 6):
        cell = ws2.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    by_month = {}
    for row in rows:
        date_val = row.get("data", "")
        month = date_val[:7] if re.match(r"^\d{4}-\d{2}", date_val or "") else "(bez daty)"
        agg = by_month.setdefault(month, {"n": 0, "netto": 0.0, "brutto": 0.0, "bad_nip": 0})
        agg["n"] += 1
        if row.get("kwota netto") is not None:
            agg["netto"] += row["kwota netto"]
        if row.get("kwota brutto") is not None:
            agg["brutto"] += row["kwota brutto"]
        if row.get("NIP OK?") == "NIE":
            agg["bad_nip"] += 1

    for month in sorted(by_month.keys()):
        agg = by_month[month]
        ws2.append([month, agg["n"], round(agg["netto"], 2), round(agg["brutto"], 2), agg["bad_nip"]])

    for col_idx in range(1, 6):
        ws2.column_dimensions[get_column_letter(col_idx)].width = 22

    wb.save(out_path)


if __name__ == "__main__":
    main()
