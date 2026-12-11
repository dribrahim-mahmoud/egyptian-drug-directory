#!/usr/bin/env python3
"""
تحديث أسعار ملف egyptian_drug_prices.csv من صفحة تغييرات الأسعار المعلنة
في خدمة «عين الدواء» (pharorg.com) وتوليد ملف drugs.json الجاهز للموقع.

الاستخدام:
    python3 scripts/refresh_from_drugeye.py
    python3 scripts/refresh_from_drugeye.py data/egyptian_drug_prices.csv --json-out data/drugs.json
    python3 scripts/refresh_from_drugeye.py data/egyptian_drug_prices.csv --export-only

المميزات:
- بدون أي مكتبات خارجية (Python 3 قياسي فقط).
- كتابة آمنة (Atomic Write) عبر ملف مؤقت لمنع تلف البيانات عند حدوث خطأ.
- معالجة أخطاء الشبكة وتغيّر بنية الصفحة والقيم غير الرقمية بدون توقف مفاجئ.
- عدم تعديل الأسماء المكررة تلقائيًا افتراضيًا (يمكن تفعيلها بـ --allow-ambiguous).
- توليد ملف JSON مضغوط متوافق مباشرة مع واجهة موقع دليل الأدوية المصرية.
"""

import argparse
import csv
import html
import json
import os
import re
import sys
import tempfile
import urllib.error
import urllib.request
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List, Optional, Tuple

FEED_URL = "http://www.drugeye.pharorg.com/drugeyeapp/discount/last-price.aspx"
UA = "Mozilla/5.0 (compatible; EgyptianDrugDirectoryBot/2.0)"


def norm(name: str) -> str:
    """توحيد الاسم الإنجليزي لتسهيل المطابقة."""
    s = (name or "").lower()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    s = re.sub(r"\b(tab|tabs|tablets?)\b", "", s)
    return re.sub(r"\s+", " ", s).strip()


def safe_float(val: Optional[str]) -> Optional[float]:
    """تحويل آمن إلى رقم عشري."""
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def fetch_feed(timeout: int = 45) -> List[Tuple[str, float, str]]:
    """سحب جدول آخر تغييرات الأسعار من صفحة عين الدواء."""
    req = urllib.request.Request(FEED_URL, headers={"User-Agent": UA})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            page = resp.read().decode("utf-8", "ignore")
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        raise RuntimeError(f"تعذر الاتصال بصفحة عين الدواء: {exc}") from exc

    if "<tr" not in page.lower():
        raise RuntimeError("بنية صفحة عين الدواء غير متوقعة (لم يتم العثور على صفوف جدول).")

    header = re.search(r"titlox'>([^<]+)</div>", page)
    if header:
        print("الصفحة:", header.group(1).strip())

    rows: List[Tuple[str, float, str]] = []
    for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", page, flags=re.S | re.I):
        cells = [
            html.unescape(re.sub(r"<[^>]+>", "", c)).strip()
            for c in re.findall(r"<td[^>]*>(.*?)</td>", tr, flags=re.S | re.I)
        ]
        if len(cells) >= 3 and cells[0] and re.match(r"^\d+(\.\d+)?$", cells[1]):
            d = cells[2]
            if len(d) == 6 and d.isdigit():
                date = f"20{d[0:2]}-{d[2:4]}-{d[4:6]}"
            else:
                date = datetime.now(timezone.utc).strftime("%Y-%m-%d")
            rows.append((cells[0], float(cells[1]), date))
    return rows


def atomic_write_csv(path: Path, fieldnames: List[str], rows: List[Dict[str, str]]) -> None:
    """كتابة آمنة لملف CSV عبر ملف مؤقت ثم استبداله."""
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".tmp_", suffix=".csv", dir=str(path.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8-sig", newline="") as fh:
            writer = csv.DictWriter(fh, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(rows)
        os.replace(tmp_name, path)
    except Exception:
        if os.path.exists(tmp_name):
            os.remove(tmp_name)
        raise


def export_web_json(rows: List[Dict[str, str]], json_path: Path) -> int:
    """تصدير ملف JSON مضغوط ومتوافق مع واجهة موقع دليل الأدوية المصرية."""
    items = []
    for r in rows:
        en = (r.get("name_en") or "").strip()
        ar = (r.get("name_ar") or "").strip()
        if not en and not ar:
            continue
        price = safe_float(r.get("price_egp"))
        if price is not None and price <= 0:
            price = None
        prev_price = safe_float(r.get("previous_price_egp"))
        if prev_price is not None and prev_price <= 0:
            prev_price = None

        drug_class = (r.get("drug_class") or "").strip()
        if drug_class == ".":
            drug_class = ""
        route = (r.get("route") or "").strip()
        if route.upper() == "UNKNOWN":
            route = ""

        obj = {
            "commercial_name_en": en,
            "commercial_name_ar": ar,
            "scientific_name": (r.get("active_ingredient") or "").strip(),
            "manufacturer": (r.get("company") or "").strip(),
            "drug_class": drug_class,
            "route": route,
            "price_egp": price,
        }
        # حقول إضافية تُضاف فقط عند وجودها لتقليل حجم الملف
        price_as_of = (r.get("price_as_of") or "").strip()
        if price_as_of:
            obj["price_as_of"] = price_as_of
        if prev_price is not None:
            obj["previous_price_egp"] = prev_price
        barcode = (r.get("barcode") or "").strip()
        if barcode:
            obj["barcode"] = barcode
        pack_units = (r.get("pack_units") or "").strip()
        if pack_units:
            obj["pack_units"] = pack_units
        flags = (r.get("flags") or "").strip()
        if flags:
            obj["flags"] = flags
        items.append(obj)

    json_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".tmp_", suffix=".json", dir=str(json_path.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            json.dump(items, fh, ensure_ascii=False, separators=(",", ":"))
        os.replace(tmp_name, json_path)
    except Exception:
        if os.path.exists(tmp_name):
            os.remove(tmp_name)
        raise
    return len(items)


def refresh_prices(
    csv_path: Path,
    json_out: Optional[Path] = None,
    allow_ambiguous: bool = False,
    export_only: bool = False,
) -> int:
    if not csv_path.exists():
        sys.exit(f"الملف غير موجود: {csv_path}")

    with open(csv_path, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.DictReader(fh))
    if not rows:
        sys.exit("ملف الأسعار فاضي.")
    cols = list(rows[0].keys())

    applied = skipped_ambiguous = applied_ambiguous = 0

    if not export_only:
        feed = fetch_feed()
        print(f"تغييرات في صفحة عين الدواء: {len(feed)}")

        by_name: Dict[str, List[Dict[str, str]]] = {}
        for r in rows:
            by_name.setdefault(norm(r.get("name_en", "")), []).append(r)

        for name, new_price, date in feed:
            cands = by_name.get(norm(name), [])
            if not cands:
                continue

            flag = ""
            if len(cands) > 1:
                if not allow_ambiguous:
                    skipped_ambiguous += 1
                    continue
                row = min(
                    cands,
                    key=lambda c: abs((safe_float(c.get("price_egp")) or 0.0) - new_price),
                )
                flag = "ambiguous_name_match"
                applied_ambiguous += 1
            else:
                row = cands[0]

            current = safe_float(row.get("price_egp"))
            if current is not None and abs(current - new_price) < 0.01:
                continue

            row["previous_price_egp"] = row.get("price_egp", "")
            row["previous_price_as_of"] = row.get("price_as_of", "")
            row["price_egp"] = f"{new_price:g}"
            row["price_as_of"] = date
            row["price_source"] = "Drug Eye (pharorg.com) public price-change feed"

            flags = [f for f in (row.get("flags") or "").split(";") if f]
            for f in ("corrected_from_live_feed", flag):
                if f and f not in flags:
                    flags.append(f)
            if current is not None and current > 0 and (new_price >= current * 2 or new_price <= current * 0.5):
                if "big_jump_check" not in flags:
                    flags.append("big_jump_check")
            row["flags"] = ";".join(flags)

            if "drugeye.pharorg.com" not in (row.get("source_urls") or ""):
                prev_urls = (row.get("source_urls") or "").strip()
                row["source_urls"] = f"{prev_urls}; {FEED_URL}" if prev_urls else FEED_URL

            applied += 1
            print(f"  {name[:45]:47s} {current} -> {new_price:g}  ({date})")

        if applied > 0:
            atomic_write_csv(csv_path, cols, rows)
            print(f"تم حفظ {applied} تغيير في {csv_path}.")
        else:
            print("لا توجد تغييرات جديدة لتطبيقها اليوم.")

        if skipped_ambiguous:
            print(f"تم تخطي {skipped_ambiguous} صنف بسبب تكرار الاسم (استخدم --allow-ambiguous لتضمينها).")
        if applied_ambiguous:
            print(f"تنبيه: منها {applied_ambiguous} صنف باسم مكرر يُنصح بمراجعتها.")

    if json_out is not None:
        count = export_web_json(rows, json_out)
        size_mb = json_out.stat().st_size / (1024 * 1024)
        print(f"تم توليد {json_out} ({count:,} صنف — {size_mb:.2f} MB).")

    return applied


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="تحديث أسعار الأدوية المصرية وتوليد JSON للموقع.")
    parser.add_argument(
        "csv_path",
        nargs="?",
        default="data/egyptian_drug_prices.csv",
        help="مسار ملف egyptian_drug_prices.csv",
    )
    parser.add_argument(
        "--json-out",
        default="data/drugs.json",
        help="مسار ملف JSON الناتج للموقع (افتراضي: data/drugs.json)",
    )
    parser.add_argument(
        "--allow-ambiguous",
        action="store_true",
        help="تطبيق التحديث على الأسماء المكررة باختيار الأقرب سعرًا مع إضافة فلاج",
    )
    parser.add_argument(
        "--export-only",
        action="store_true",
        help="توليد ملف JSON من الـ CSV الحالي فقط بدون الاتصال بالإنترنت",
    )
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    refresh_prices(
        csv_path=Path(args.csv_path),
        json_out=Path(args.json_out) if args.json_out else None,
        allow_ambiguous=args.allow_ambiguous,
        export_only=args.export_only,
    )
