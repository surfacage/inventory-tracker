#!/usr/bin/env python3
"""
receipt_to_excel.py - read receipt photos and append item + price rows to an Excel file.

Usage:
    python receipt_to_excel.py receipt1.jpg [receipt2.png ...] -o receipts.xlsx

Requires: pip install pytesseract opencv-python pillow openpyxl
          plus the Tesseract OCR program (https://github.com/tesseract-ocr/tesseract)
"""
import argparse
import re
import sys
from datetime import date
from pathlib import Path

import cv2
import numpy as np
import pytesseract
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# A price at the end of a line: 12.99, 1,234.50, $5.00, 5.00-, 5,00
PRICE_RE = re.compile(r"(?<![\d.,])[$₱€£]?\s?(\d{1,3}(?:[,]\d{3})*[.,]\d{2}|\d+[.,]\d{2})\s*-?\s*[A-Za-z]?\s*$")
# Lines that are totals / payment info, not purchased items
SKIP_RE = re.compile(
    r"\b(sub\s?-?total|total|tax|vat|change|cash|card|visa|master\s?card|amount|balance|"
    r"tender|discount|savings|payment|tip|gratuity|rounding|due|debit|credit|thank)\b", re.I)
TOTAL_RE = re.compile(r"\b(grand\s+total|total\s+due|amount\s+due|total)\b", re.I)
DATE_RE = re.compile(r"(\d{1,4}[/-]\d{1,2}[/-]\d{2,4})")


def preprocess(path):
    """Grayscale, upscale, denoise, threshold - helps OCR on phone photos."""
    img = cv2.imread(str(path))
    if img is None:
        raise ValueError(f"Could not read image: {path}")
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    h, w = gray.shape
    if w < 1200:
        scale = 1200 / w
        gray = cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
    gray = cv2.fastNlMeansDenoising(gray, None, 10, 7, 21)
    return cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                                 cv2.THRESH_BINARY, 31, 15)


def ocr_lines(path):
    """OCR word boxes, then rebuild rows by vertical position so that an item name
    and its far-right price end up on the same line."""
    d = pytesseract.image_to_data(preprocess(path), config="--oem 3 --psm 6",
                                  output_type=pytesseract.Output.DICT)
    words = [(d["left"][i], d["top"][i] + d["height"][i] / 2, d["height"][i], d["text"][i].strip())
             for i in range(len(d["text"]))
             if d["text"][i].strip() and float(d["conf"][i]) > 0]
    words.sort(key=lambda w: w[1])
    rows, cur, cur_y = [], [], None
    for w in words:
        if cur and abs(w[1] - cur_y) > 0.6 * w[2]:
            rows.append(cur)
            cur = []
        cur.append(w)
        cur_y = sum(x[1] for x in cur) / len(cur)
    if cur:
        rows.append(cur)
    return [" ".join(x[3] for x in sorted(r)) for r in rows]


def to_float(s):
    s = s.replace(" ", "")
    if re.search(r",\d{2}$", s) and "." not in s:   # 5,00 -> 5.00
        s = s.replace(",", ".")
    return float(s.replace(",", ""))


def parse(lines):
    items, total, subtotal, receipt_date = [], None, None, None
    for ln in lines:
        if receipt_date is None and (m := DATE_RE.search(ln)):
            receipt_date = m.group(1)
        m = PRICE_RE.search(ln)
        if not m:
            continue
        price = to_float(m.group(1))
        name = ln[:m.start()].strip(" .:-*$")
        if re.search(r"sub\s?-?total", ln, re.I):
            subtotal = price
            continue
        if TOTAL_RE.search(ln):
            total = price
            continue
        if SKIP_RE.search(ln) or len(name) < 2 or not re.search(r"[A-Za-z]", name):
            continue
        items.append((name, price))
    return items, (subtotal if subtotal is not None else total), receipt_date


def write_excel(rows, out):
    headers = ["Date", "Source file", "Item", "Price"]
    out = Path(out)
    if out.exists():
        wb = load_workbook(out)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Receipts"
        ws.append(headers)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="305496")
        ws.freeze_panes = "A2"
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        row[0].number_format = '#,##0.00'
    for i, w in enumerate([14, 24, 40, 12], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    wb.save(out)


def main():
    ap = argparse.ArgumentParser(description="Receipt image(s) -> Excel")
    ap.add_argument("images", nargs="+")
    ap.add_argument("-o", "--output", default="receipts.xlsx")
    a = ap.parse_args()

    rows = []
    for img in a.images:
        lines = ocr_lines(img)
        items, total, rdate = parse(lines)
        rdate = rdate or date.today().isoformat()
        s = sum(p for _, p in items)
        print(f"{img}: {len(items)} items, sum {s:.2f}"
              + (f", receipt total {total:.2f}" if total is not None else ""))
        if total is not None and abs(s - total) > 0.01:
            print("  ! items don't add up to the total (tax/discounts, or an OCR miss) - please review")
        rows += [(rdate, Path(img).name, n, p) for n, p in items]
    write_excel(rows, a.output)
    print(f"Wrote {len(rows)} rows to {a.output}")


if __name__ == "__main__":
    sys.exit(main())
