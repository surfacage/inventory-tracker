# inventory-tracker

Reads photos of receipts with OCR and appends each item and price to an Excel file.

## Setup
1. Install [Tesseract OCR](https://github.com/tesseract-ocr/tesseract).
2. `pip install -r requirements.txt`

## Usage
```
python receipt_to_excel.py receipt1.jpg receipt2.jpg -o receipts.xlsx
```
Output columns: Date, Source file, Item, Price. Re-running appends to the same file.
If items don't add up to the receipt subtotal/total, a warning is printed for review.
