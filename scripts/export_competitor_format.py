#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
export_competitor_format.py — يبني ملف إكسل بترتيب الأعمدة المطلوب في السوق
(Builds an Excel export of the whole price database in a market-standard column layout.)

WHAT IT PRODUCES
  One sheet, RTL, frozen header, autofilter, wrapped text, 27k+ rows, in this
  exact column order (headers kept in Arabic as the market expects them):

    1  id
    2  الاسم انجلش
    3  الاسم عربي
    4  سعر قديم
    5  سعر جديد
    6  تركيبة/مادة فعالة
    7  شركة
    8  تصنيف
    9  وحدات صغرى
    10 حجم/وزن
    11 تركيز
    12 شكل صيدلاني
    13 باركود دولي
    14 تاريخ تحديث سعر

WHY SOME CELLS ARE EMPTY ON PURPOSE
  Nothing in this file is guessed. Columns 9-12 (وحدات صغرى, حجم/وزن, تركيز,
  شكل صيدلاني) are parsed out of the product's English name; when the name does
  not carry the fact clearly, the cell is left blank rather than filled with a
  plausible-looking value. سعر قديم, باركود دولي, تركيبة, شركة and تصنيف are
  limited by what the upstream data carries, so their coverage is what it is.
  تاريخ تحديث سعر is the date we last confirmed that price — for rows that have
  not changed since the base snapshot it is the snapshot date, not a real
  change date. Do not relabel it as one.

WHAT IS NOT AVAILABLE AND STAYS OUT
  Number of strips (وحدات), local/imported (محلي/مستورد) and a popularity score
  (شهرة الصنف). Our sources do not carry them and they cannot be derived.

RUN
  python3 scripts/export_competitor_format.py
  python3 scripts/export_competitor_format.py --csv data/egyptian_drug_prices.csv --out-dir dist
  python3 scripts/export_competitor_format.py --no-base      # skip the category re-merge, no network

DEPENDENCY
  openpyxl  (pip install openpyxl). Everything else is the Python standard library.
"""

import argparse
import csv
import math
import os
import re
import sys
import urllib.error
import urllib.request
from datetime import date
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
except ImportError:  # pragma: no cover
    sys.exit("openpyxl مطلوب: pip install openpyxl")

BASE_URL = "https://raw.githubusercontent.com/mahmoudfalous/eg-drugs/main/data/eg_drugs.csv"
UA = "Mozilla/5.0 (compatible; EgyptianDrugDirectoryExport/1.0)"

HEADERS = ["id", "الاسم انجلش", "الاسم عربي", "سعر قديم", "سعر جديد",
           "تركيبة/مادة فعالة", "شركة", "تصنيف", "وحدات صغرى", "حجم/وزن",
           "تركيز", "شكل صيدلاني", "باركود دولي", "تاريخ تحديث سعر"]

# ------------------------------------------------------------------ parsers
FORMS = [
    ("tablet", r"\b(f\.?c\.?\s*tabs?\.?|f\.?c\.?\s*tablets?|tabs?\.?|tablets?|caplets?|chewable\s*tabs?|gastro.?resistant\s*tabs?|effervescent\s*tabs?|orodispersible\s*tabs?)\b"),
    ("capsule", r"\b(caps?\.?|capsules?|soft\s?gels?)\b"),
    ("ampoule", r"\b(amps?\.?|ampoules?|ampoul\.?)\b"),
    ("vial", r"\bvials?\.?\b"),
    ("syringe", r"\bsyringes?\b"),
    ("sachet", r"\bsachets?\b"),
    ("suppository", r"\b(supp\.?|suppositor(y|ies))\b"),
    ("syrup", r"\bsyrup\b"),
    ("suspension", r"\b(susp\.?|suspension)\b"),
    ("oral drops", r"\boral\s*drops?\b"),
    ("eye drops", r"\beye\s*drops?\b"),
    ("ear drops", r"\bear\s*drops?\b"),
    ("cream", r"\bcreams?\b"),
    ("ointment", r"\b(ointments?|oint\.?)\b"),
    ("gel", r"\bgels?\b"),
    ("lotion", r"\blotions?\b"),
    ("spray", r"\bsprays?\b"),
    ("film", r"\bfilms?\b"),
    ("shampoo", r"\bshampoo\b"),
    ("soap", r"\bsoap\b"),
    ("solution", r"\b(sol\.?|solution)\b"),
    ("emulsion", r"\bemulsion\b"),
    ("granules", r"\bgranules?\b"),
    ("powder", r"\bpowders?\b"),
    ("inhaler", r"\b(inhaler|inhalation)\b"),
    ("patch", r"\bpatch(es)?\b"),
    ("pessary", r"\bpessar(y|ies)\b"),
    ("enema", r"\benema\b"),
    ("lozenge", r"\blozenges?\b"),
    ("mouth wash", r"\b(mouth\s?wash|gargle)\b"),
    ("paint", r"\bpaint\b"),
    ("wash", r"\b(facial\s*wash|face\s*wash|wash)\b"),
    ("cleanser", r"\bcleanser\b"),
    ("oil", r"\boils?\b"),
    ("mask", r"\bmasks?\b"),
    ("foam", r"\bfoam\b"),
    ("piece", r"\bpieces?\b"),
    ("drop", r"\bdrops?\b"),
]

LIQUIDISH = {"syrup", "suspension", "oral drops", "eye drops", "ear drops", "solution",
             "lotion", "cream", "gel", "ointment", "shampoo", "spray", "ampoule", "vial",
             "enema", "emulsion", "wash", "cleanser", "oil", "mask", "paint", "foam",
             "mouth wash", "inhaler", "drop"}
SOLID_DOSE = {"ampoule", "vial", "inhaler"}

UNIT_FORM_RE = re.compile(r"\b(f\.?c\.?\s*tabs?\.?|f\.?c\.?\s*tablets?|tabs?\.?|tablets?|caplets?|caps?\.?|capsules?|sachets?|amps?\.?|ampoules?|supp\.?|suppositor\w*|vials?|pieces?)\b")
SIZE_RE = re.compile(r"(\d{1,4}(?:\.\d+)?)\s*(ml|millilit\w*|gm|grams?|g|cm|l|kg)\b", re.I)
STRENGTH_RE = re.compile(r"(\d{1,7}(?:[.,]\d+)?(?:\s*/\s*\d{1,7}(?:[.,]\d+)?)?)\s*(mg|mcg|gm|g|iu|i\.u\.?|miu|%|ceip\s*unit)(?![a-z0-9])", re.I)
STRENGTH_UNITS = {"mg", "mcg", "gm", "g", "iu", "i.u.", "i.u", "miu", "%", "ml", "cm", "kg", "l"}
CTRL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def clean(value):
    """Strip control characters and collapse runs of spaces."""
    if value is None:
        return ""
    text = CTRL.sub(" ", str(value))
    return re.sub(r"[ \t]+", " ", text).strip()


def get_form(name):
    lowered = name.lower()
    for label, pattern in FORMS:
        if re.search(pattern, lowered):
            return label
    return None


def get_minor_units(name, form):
    """Tablets/capsules/amps per pack, taken from the name only."""
    if form is None:
        return None
    lowered = name.lower()
    match = UNIT_FORM_RE.search(lowered)
    if not match:
        return None
    prefix = lowered[:match.start()]
    multiplied = re.search(r"(\d{1,3})\s*[x*]\s*(\d{1,3})\s*$", prefix)
    if multiplied:
        first, second = int(multiplied.group(1)), int(multiplied.group(2))
        if 0 < first < 100 and 0 < second < 100:
            return first * second
    tokens = prefix.split()
    for index in range(len(tokens) - 1, max(-1, len(tokens) - 6), -1):
        token = tokens[index]
        if not re.fullmatch(r"\d{1,4}", token):
            continue
        following = tokens[index + 1] if index + 1 < len(tokens) else ""
        if following.strip(".,") in STRENGTH_UNITS:   # that number is a strength, not a count
            continue
        value = int(token)
        return value if 0 < value <= 9999 else None
    return None


def get_size(name, form):
    """Volume or weight of the pack, only for liquids and topicals."""
    if form not in LIQUIDISH:
        return None
    matches = list(SIZE_RE.finditer(name.lower()))
    if not matches:
        return None
    match = matches[-1]                     # the container size is the last size token
    value = match.group(1)
    unit = match.group(2).lower()
    unit = {"millilitre": "ml", "milliliter": "ml", "gram": "gm", "grams": "gm",
            "g": "gm", "ml": "ml", "gm": "gm", "cm": "cm", "l": "l", "kg": "kg"}.get(unit, unit)
    try:
        if float(value) <= 0:
            return None
    except ValueError:
        return None
    return f"{value} {unit}"


def get_strength(name, form):
    """Strength of the active ingredient, e.g. '500 mg', '0.05%', '1 gm'."""
    lowered = name.lower()
    if "+" in lowered:                      # combination strengths are ambiguous
        return None
    found = STRENGTH_RE.findall(lowered)
    if not found:
        return None
    if len({number.strip() + unit.lower() for number, unit in found}) > 1:
        return None                         # two different strengths in one name
    value, unit = found[0]
    value = value.replace(" ", "").replace(",", ".")
    unit = unit.lower()
    unit = {"g": "gm", "i.u.": "i.u", "i.u": "i.u", "iu": "i.u"}.get(unit, unit)
    strength = f"{value}%" if unit == "%" else f"{value} {unit}"
    size = get_size(name, form)
    if size is not None and strength == size and form not in SOLID_DOSE:
        return None                         # the only number+unit is the pack size
    return strength


def to_float(value):
    value = (value or "").strip()
    if not value:
        return None
    try:
        return float(value)
    except ValueError:
        return None


# ------------------------------------------------------------------ data
def load_categories(path, cache, allow_fetch):
    """id -> category, from the upstream base dataset (used only to fill blanks)."""
    if not allow_fetch and not cache.exists():
        return {}
    if allow_fetch:
        try:
            request = urllib.request.Request(BASE_URL, headers={"User-Agent": UA})
            with urllib.request.urlopen(request, timeout=60) as response:
                payload = response.read()
            cache.parent.mkdir(parents=True, exist_ok=True)
            cache.write_bytes(payload)
            print(f"تم تحديث نسخة التصنيفات من eg-drugs ({len(payload)//1024} KB).")
        except (urllib.error.URLError, TimeoutError, OSError) as exc:
            print(f"تنبيه: تعذر سحب التصنيفات ({exc}) — سيتم استخدام النسخة المحفوظة إن وجدت.")
    if not cache.exists():
        print("تنبيه: لا توجد نسخة محفوظة للتصنيفات؛ سيتم استخدام تصنيف الملف الأساسي فقط.")
        return {}
    with open(cache, encoding="utf-8-sig", newline="") as handle:
        return {row["id"]: clean(row.get("description")) for row in csv.DictReader(handle)}


def build_rows(rows, categories):
    output = []
    for row in rows:
        name_en = clean(row.get("name_en"))
        form = get_form(name_en)

        category = clean(row.get("drug_class"))
        if not category or category == ".":
            category = categories.get(row.get("drug_id"), "")
        if category == ".":
            category = ""
        category = category.lower()

        try:
            price_date = date.fromisoformat(clean(row.get("price_as_of")))
        except ValueError:
            price_date = None

        barcode = clean(row.get("barcode"))
        barcode = int(barcode) if barcode.isdigit() else None

        output.append([
            int(row["drug_id"]),
            name_en,
            clean(row.get("name_ar")),
            to_float(row.get("previous_price_egp")),
            to_float(row.get("price_egp")),
            clean(row.get("active_ingredient")),
            clean(row.get("company")),
            category,
            get_minor_units(name_en, form),
            get_size(name_en, form),
            get_strength(name_en, form),
            form,
            barcode,
            price_date,
        ])
    return output


# ------------------------------------------------------------------ xlsx
def write_workbook(output_rows, target, sheet_name):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = sheet_name
    sheet.sheet_view.rightToLeft = True

    sheet.append(HEADERS)
    for cell in sheet[1]:
        cell.font = Font(bold=True, size=11)
        cell.fill = PatternFill("solid", fgColor="E8E8E8")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in output_rows:
        sheet.append(row)

    widths = {"A": 8, "B": 42, "C": 32, "D": 11, "E": 11, "F": 34, "G": 28, "H": 30,
              "I": 11, "J": 11, "K": 13, "L": 13, "M": 16, "N": 14}
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width

    wrap_columns = {"B", "C", "F", "G", "H"}
    for letter in "ABCDEFGHIJKLMN":
        for cell in sheet[letter][1:]:
            cell.alignment = Alignment(vertical="top", wrap_text=letter in wrap_columns)

    for cell in sheet["D"][1:] + sheet["E"][1:]:
        cell.number_format = "0.##"
    for cell in sheet["I"][1:]:
        cell.number_format = "0"
    for cell in sheet["M"][1:]:
        cell.number_format = "0"
    for cell in sheet["N"][1:]:
        cell.number_format = "yyyy-mm-dd"

    # row heights so wrapped text shows fully in every spreadsheet app
    characters = {"B": 42, "C": 32, "F": 34, "G": 28, "H": 30}
    sheet.row_dimensions[1].height = 34
    for index, row in enumerate(output_rows, start=2):
        lines = 1
        for letter, width in characters.items():
            value = row["ABCDEFGHIJKLMN".index(letter)]
            if value:
                lines = max(lines, math.ceil(len(str(value)) / (width * 0.95)))
        sheet.row_dimensions[index].height = min(90, max(15, lines * 14.5))

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:N{sheet.max_row}"

    target.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(target)


# ------------------------------------------------------------------ main
def main():
    parser = argparse.ArgumentParser(description="تصدير قاعدة الأسعار بترتيب أعمدة السوق إلى ملف إكسل.")
    parser.add_argument("--csv", default="data/egyptian_drug_prices.csv", help="مسار ملف الأسعار")
    parser.add_argument("--out-dir", default="dist", help="مجلد الملف الناتج")
    parser.add_argument("--cache", default=".cache/eg_drugs.csv", help="نسخة محفوظة من قاعدة التصنيفات")
    parser.add_argument("--no-base", action="store_true", help="بدون سحب التصنيفات من الإنترنت")
    parser.add_argument("--date", default=None, help="تاريخ التصدير YYYY-MM-DD (افتراضي: اليوم)")
    args = parser.parse_args()

    csv_path = Path(args.csv)
    if not csv_path.exists():
        sys.exit(f"الملف غير موجود: {csv_path}")

    with open(csv_path, encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    if not rows:
        sys.exit("ملف الأسعار فاضي.")

    categories = load_categories(csv_path, Path(args.cache), not args.no_base)
    output_rows = build_rows(rows, categories)

    export_date = args.date or date.today().isoformat()
    target = Path(args.out_dir) / f"egyptian_drug_directory_export_{export_date}.xlsx"
    write_workbook(output_rows, target, f"data_export_{export_date}")

    filled = [sum(1 for row in output_rows if row[i] not in (None, "")) for i in range(len(HEADERS))]
    print(f"تم إنشاء {target} — {len(output_rows):,} صنف، {target.stat().st_size/1024/1024:.2f} MB")
    for header, count in zip(HEADERS, filled):
        print(f"  {header:22s} {count:6d}  {count/len(output_rows)*100:5.1f}%")
    return 0


if __name__ == "__main__":
    sys.exit(main())
