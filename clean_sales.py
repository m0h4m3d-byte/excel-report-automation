#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Monthly sales file -> clean data + report workbook.

Takes a messy sales export (duplicate rows, empty cells, dates written in
several formats, customer names spelled inconsistently, numbers stored as
text, wrong or missing totals) and produces a clean workbook with:

  * الملخص            summary sheet with KPIs, monthly totals and charts
  * البيانات النظيفة  the cleaned rows
  * سجل التغييرات      a log of every fix, with row counts

Usage:
    python clean_sales.py
    python clean_sales.py --input sales_raw.xlsx --output sales_report.xlsx
"""

import argparse
import math
import re
from difflib import SequenceMatcher
from collections import Counter
from datetime import date, datetime, timedelta

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.pagebreak import Break
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------
# Constants
# --------------------------------------------------------------------------

COLUMNS = {
    "invoice": "رقم الفاتورة",
    "date": "التاريخ",
    "customer": "العميل",
    "city": "المدينة",
    "product": "المنتج",
    "qty": "الكمية",
    "price": "سعر الوحدة",
    "total": "الإجمالي",
    "rep": "مندوب المبيعات",
    "status": "الحالة",
}

TEXT_COLS = ["invoice", "customer", "city", "product", "rep", "status"]

ORG_WORDS = {"شركه", "مؤسسه", "مصنع", "متجر", "مكتب", "مجموعه", "شركة", "مؤسسة"}
SUFFIX_WORDS = {"للتجاره", "للتجارة", "للمقاولات", "والتوزيع"}

AR_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩٫", "0123456789.")
AR_MONTHS = {
    "يناير": 1, "فبراير": 2, "مارس": 3, "ابريل": 4, "أبريل": 4, "مايو": 5,
    "يونيو": 6, "يوليو": 7, "اغسطس": 8, "أغسطس": 8, "سبتمبر": 9,
    "اكتوبر": 10, "أكتوبر": 10, "نوفمبر": 11, "ديسمبر": 12,
}
AR_MONTH_NAMES = ["", "يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو",
                  "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"]

UNKNOWN = "غير محدد"


# --------------------------------------------------------------------------
# Small helpers
# --------------------------------------------------------------------------

class ChangeLog:
    """Collects the fixes we made so we can print and store them."""

    def __init__(self):
        self.entries = []  # (label, count, note)

    def add(self, label, count, note=""):
        self.entries.append((label, int(count), note))

    def lines(self):
        out = []
        for label, count, note in self.entries:
            line = f"{label}: {count}"
            if note:
                line += f" ({note})"
            out.append(line)
        return out

    def print(self):
        print("سجل التغييرات")
        print("-" * 46)
        for line in self.lines():
            print("  " + line)
        print("-" * 46)


def clean_header(value):
    """Header cells carry stray and doubled spaces."""
    text = str(value if value is not None else "")
    text = text.replace("\u0640", "")
    return re.sub(r"\s+", " ", text).strip()


def norm_text(value):
    """Normalised key form: no tatweel/diacritics, unified alef, ta, ya."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    text = str(value)
    text = re.sub(r"[\u0640]", "", text)
    text = re.sub(r"[\u064B-\u0652]", "", text)
    for a, b in (("أ", "ا"), ("إ", "ا"), ("آ", "ا"), ("ٱ", "ا"), ("ة", "ه"), ("ى", "ي")):
        text = text.replace(a, b)
    return re.sub(r"\s+", " ", text).strip()


def tidy_text(value):
    """Display form: single spaces, no stray padding, nothing else touched."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None
    return re.sub(r"\s+", " ", str(value)).strip() or None


def customer_key(name):
    """'شركه النور للتجاره' and 'النور' both collapse to 'النور'."""
    words = [w for w in norm_text(name).split() if w not in ORG_WORDS]
    words = [w for w in words if w not in SUFFIX_WORDS]
    return " ".join(words)


def bare(key):
    """Drops the Arabic article so 'الدلتا' and 'دلتا' compare equal."""
    return " ".join(w[2:] if w.startswith("ال") and len(w) > 3 else w for w in key.split())


def merge_similar(keys):
    """Groups keys that name the same customer: 'دلتا' with 'الدلتا', etc."""
    groups = []
    for key in sorted(keys, key=len, reverse=True):
        for group in groups:
            head = group[0]
            short, long_ = sorted((bare(key), bare(head)), key=len)
            same_words = set(short.split()) <= set(long_.split())
            close = SequenceMatcher(None, bare(key), bare(head)).ratio() >= 0.85
            if same_words or close:
                group.append(key)
                break
        else:
            groups.append([key])
    return {key: group[0] for group in groups for key in group}


def to_number(value):
    """Numbers arrive as 12, '12 ', '١٢', '1,250.00', '-' or empty."""
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).translate(AR_DIGITS)
    text = text.replace(",", "").replace("\u066c", "").replace("\u00a0", "").replace(" ", "")
    if text in ("", "-", "—", "غ.م", "غير متوفر"):
        return None
    text = re.sub(r"[^\d.\-]", "", text)
    try:
        return float(text)
    except ValueError:
        return None


def to_date(value):
    """Real dates, ISO strings, dd/mm/yyyy, '14 فبراير 2026', Excel serials."""
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, pd.Timestamp):
        return value.date()
    if isinstance(value, (int, float)):
        if 20000 <= float(value) <= 80000:  # Excel serial number
            return date(1899, 12, 30) + timedelta(days=int(value))
        return None
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    match = re.match(r"^(\d{1,2})\s+([\u0621-\u064A]+)\s+(\d{4})$", text)
    if match:
        day, month_name, year = match.groups()
        month = AR_MONTHS.get(norm_text(month_name))
        if month:
            return date(int(year), month, int(day))
    return None


def month_label(d):
    return f"{AR_MONTH_NAMES[d.month]} {d.year}"


def money(value):
    return f"{value:,.0f}"


# --------------------------------------------------------------------------
# Cleaning pipeline
# --------------------------------------------------------------------------

def load(path):
    raw = pd.read_excel(path, dtype=object, sheet_name=0, header=None)
    # The demo file has a title, a note and a blank row above the header.
    header_at = None
    for idx in range(min(12, len(raw))):
        cells = [clean_header(v) for v in raw.iloc[idx].tolist()]
        if "رقم الفاتورة" in cells and "التاريخ" in cells:
            header_at = idx
            break
    if header_at is None:
        raise SystemExit("لم أجد صف العناوين في الملف. تأكد أن الملف فيه عمود «رقم الفاتورة».")
    raw_headers = raw.iloc[header_at].tolist()
    df = raw.iloc[header_at + 1:].copy()
    df.columns = [clean_header(v) for v in raw_headers]
    df = df.dropna(how="all")
    df = df.reset_index(drop=True)
    return df, raw_headers


def clean(path, log):
    df, raw_headers = load(path)
    log.add("صفوف مقروءة من الملف بعد حذف الصفوف الفاضية", len(df))

    # 1) headers ---------------------------------------------------------
    original = [clean_header(c) for c in df.columns]
    mapped, renamed = {}, 0
    for col in original:
        target = None
        for key, header in COLUMNS.items():
            if norm_text(col) == norm_text(header):
                target = key
                break
        if target and target in mapped.values():
            continue
        if target:
            mapped[col] = target
        else:
            mapped[col] = col
    df = df.rename(columns=mapped)
    log.add("أعمدة تعرّف عليها السكربت", len(COLUMNS))
    spaced = sum(1 for h in raw_headers if str(h) != clean_header(h))
    log.add("عناوين أعمدة كان فيها مسافات زائدة", spaced)

    missing = [COLUMNS[k] for k in COLUMNS if k not in df.columns]
    if missing:
        raise SystemExit("أعمدة ناقصة في الملف: " + ", ".join(missing))
    df = df[list(COLUMNS.keys())]

    # 2) text cells ------------------------------------------------------
    text_fixed = 0
    for col in TEXT_COLS:
        before = df[col].astype(object)
        df[col] = before.map(tidy_text)
        text_fixed += int(sum(1 for a, b in zip(before, df[col])
                              if a is not None and b is not None and str(a) != str(b)))
    log.add("خلايا نصية نظفت من المسافات الزائدة", text_fixed)

    # 3) invoice numbers -------------------------------------------------
    df["invoice"] = df["invoice"].map(lambda v: re.sub(r"\s+", "", str(v)).upper() if v else None)
    log.add("أرقام فواتير موحّدة الشكل", int(df["invoice"].notna().sum()))

    # 4) dates -----------------------------------------------------------
    raw_dates = df["date"].tolist()
    parsed = [to_date(v) for v in raw_dates]
    text_dates = sum(1 for v, p in zip(raw_dates, parsed)
                     if p is not None and not isinstance(v, (date, datetime, pd.Timestamp)))
    df["date"] = parsed
    log.add("تواريخ مقروءة من صيغ مختلفة", text_dates, "ISO، يوم/شهر/سنة، شهور عربية، أرقام إكسل")
    bad_dates = int(df["date"].isna().sum())
    if bad_dates:
        df = df[df["date"].notna()]
        log.add("صفوف بلا تاريخ صالح استُبعدت", bad_dates)

    # 5) numbers stored as text ------------------------------------------
    text_numbers = 0
    for col in ("qty", "price", "total"):
        before = df[col].tolist()
        after = [to_number(v) for v in before]
        text_numbers += sum(1 for a, b in zip(before, after)
                            if b is not None and isinstance(a, str))
        df[col] = after
    log.add("خلايا رقمية كانت نصًا فحُوّلت", text_numbers, "فواصل آلاف، مسافات، أرقام هندية")

    # 6) customer names --------------------------------------------------
    df["customer_key"] = df["customer"].map(customer_key)
    names_before = df["customer"].dropna().nunique()
    merged = merge_similar({k for k in df["customer_key"] if k})
    df["customer_key"] = df["customer_key"].map(lambda k: merged.get(k, k))
    canonical = {}
    for key, group in df.groupby("customer_key"):
        display = Counter(group["customer"].dropna()).most_common(1)
        canonical[key] = display[0][0] if display else key
    df["customer"] = df["customer_key"].map(canonical)
    log.add("أسماء عملاء موحّدة", len(canonical), f"كانت {names_before} شكلًا مختلفًا")

    # 6b) cities ---------------------------------------------------------
    before_cities = df["city"].dropna().nunique()
    spellings = {}
    for city in df["city"].dropna().unique():
        spellings.setdefault(norm_text(city), []).append(city)
    display_city = {k: Counter(v).most_common(1)[0][0] for k, v in spellings.items()}
    df["city"] = df["city"].map(lambda c: display_city.get(norm_text(c), c) if c else c)
    log.add("مدن موحّدة الشكل", df["city"].dropna().nunique(), f"كانت {before_cities} شكلًا")

    # 7) fill gaps -------------------------------------------------------
    city_fill = 0
    city_mode = df.dropna(subset=["city"]).groupby("customer_key")["city"].agg(
        lambda s: s.value_counts().index[0])
    for idx in df.index[df["city"].isna()]:
        key = df.at[idx, "customer_key"]
        if key in city_mode.index:
            df.at[idx, "city"] = city_mode[key]
            city_fill += 1
    log.add("مدن ناقصة استُكملت من مدينة العميل نفسها", city_fill)

    qty_fill = int(df["qty"].isna().sum())
    if qty_fill:
        df.loc[df["qty"].isna(), "qty"] = 1.0
    log.add("كميات ناقصة عُوّضت بـ 1", qty_fill)

    price_fill = int(df["price"].isna().sum())
    if price_fill:
        median = df.dropna(subset=["price"]).groupby("product")["price"].median()
        for idx in df.index[df["price"].isna()]:
            prod = df.at[idx, "product"]
            df.at[idx, "price"] = float(median.get(prod, df["price"].median()))
    log.add("أسعار ناقصة عُوّضت بمتوسط سعر نفس المنتج", price_fill)

    rep_fill = int(df["rep"].isna().sum())
    df["rep"] = df["rep"].fillna(UNKNOWN)
    log.add("مندوبين ناقصين سُجّلوا «غير محدد»", rep_fill)

    status_fill = int(df["status"].isna().sum())
    df["status"] = df["status"].fillna(UNKNOWN)
    log.add("حالات ناقصة سُجّلت «غير محدد»", status_fill)

    # 8) totals ----------------------------------------------------------
    calculated = (df["qty"].fillna(0) * df["price"].fillna(0)).round(2)
    wrong = df["total"].isna() | ((df["total"] - calculated).abs() > 1.0)
    wrong_count = int(wrong.sum())
    empty_totals = int(df["total"].isna().sum())
    df["total"] = calculated
    log.add("إجماليات أُعيد حسابها", wrong_count, f"منها {empty_totals} خلية فاضية")

    # 9) duplicates ------------------------------------------------------
    before = len(df)
    df = df.drop_duplicates(subset=["invoice", "date", "customer_key", "product", "qty"], keep="first")
    removed = before - len(df)
    log.add("صفوف مكررة حُذفت", removed)

    # 10) tidy up --------------------------------------------------------
    df["qty"] = df["qty"].astype(int)
    df = df.sort_values(["date", "invoice"]).reset_index(drop=True)
    df = df[["invoice", "date", "customer", "city", "product",
             "qty", "price", "total", "rep", "status", "customer_key"]]
    log.add("الصفوف في التقرير النهائي", len(df))
    return df


# --------------------------------------------------------------------------
# Report workbook
# --------------------------------------------------------------------------

TEAL = "1F4E5A"
SAND = "F2F6F7"
GOLD = "C08A2E"
GREY = "6B7A80"


def style_header(ws, row, first_col, last_col, fill=TEAL):
    for col in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = Font(bold=True, color="FFFFFF", size=11)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.alignment = Alignment(horizontal="center", vertical="center")


def write_report(df, path, log):
    months = sorted({(d.year, d.month) for d in df["date"]})
    monthly = (df.assign(month=df["date"].map(lambda d: date(d.year, d.month, 1)))
                 .groupby("month")
                 .agg(invoices=("invoice", "nunique"), total=("total", "sum"))
                 .reset_index()
                 .sort_values("month")
                 .reset_index(drop=True))
    monthly["label"] = monthly["month"].map(month_label)

    top_customers = df.groupby("customer").agg(
        invoices=("invoice", "nunique"), total=("total", "sum")).sort_values(
        "total", ascending=False).head(6).reset_index()

    products = df.groupby("product").agg(
        qty=("qty", "sum"), total=("total", "sum")).sort_values(
        "total", ascending=False).reset_index()

    status_order = ["مكتملة", "معلقة", "مرتجع", UNKNOWN]
    status = df.groupby("status").agg(
        invoices=("invoice", "nunique"), total=("total", "sum")).reset_index()
    status["order"] = status["status"].map(
        lambda s: status_order.index(s) if s in status_order else len(status_order))
    status = status.sort_values("order").drop(columns="order").reset_index(drop=True)

    total_sales = float(df["total"].sum())
    invoice_count = int(df["invoice"].nunique())
    customer_count = int(df["customer"].nunique())
    returned = float(status.loc[status["status"] == "مرتجع", "total"].sum())
    return_rate = (returned / total_sales * 100) if total_sales else 0.0

    wb = Workbook()

    # ---------------- summary ----------------
    ws = wb.active
    ws.title = "الملخص"
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.tabColor = TEAL

    first, last = months[0], months[-1]
    period = f"{AR_MONTH_NAMES[first[1]]} {first[0]} — {AR_MONTH_NAMES[last[1]]} {last[0]}"

    ws.merge_cells("A1:F1")
    ws["A1"] = "تقرير المبيعات"
    ws["A1"].font = Font(bold=True, size=20, color=TEAL)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:F2")
    ws["A2"] = period + "  ·  بيانات تجريبية (Demo data)"
    ws["A2"].font = Font(size=10, color=GREY)
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")

    kpis = [
        ("إجمالي المبيعات", money(total_sales)),
        ("عدد الفواتير", f"{invoice_count:,}"),
        ("متوسط الفاتورة", money(total_sales / invoice_count if invoice_count else 0)),
        ("عدد العملاء", f"{customer_count}"),
        ("إجمالي القطع", f"{int(df['qty'].sum()):,}"),
        ("نسبة المرتجعات من المبيعات", f"{return_rate:.1f}%"),
    ]
    ws["A4"] = "المؤشرات"
    ws["A4"].font = Font(bold=True, size=12, color=TEAL)
    ws["A5"] = "المؤشر"
    ws["B5"] = "القيمة"
    style_header(ws, 5, 1, 2)
    for i, (label, value) in enumerate(kpis, start=6):
        ws.cell(row=i, column=1, value=label).font = Font(size=10, color=GREY)
        c = ws.cell(row=i, column=2, value=value)
        c.font = Font(bold=True, size=11, color="1A1A1A")
        c.alignment = Alignment(horizontal="center")
        if i % 2 == 0:
            for col in (1, 2):
                ws.cell(row=i, column=col).fill = PatternFill("solid", fgColor=SAND)

    ws["D4"] = "المبيعات الشهرية"
    ws["D4"].font = Font(bold=True, size=12, color=TEAL)
    for j, head in enumerate(["الشهر", "عدد الفواتير", "إجمالي المبيعات"], start=4):
        ws.cell(row=5, column=j, value=head)
    style_header(ws, 5, 4, 6)
    for i, row in enumerate(monthly.itertuples(index=False), start=6):
        ws.cell(row=i, column=4, value=row[3]).alignment = Alignment(horizontal="center")
        ws.cell(row=i, column=5, value=int(row[1])).alignment = Alignment(horizontal="center")
        c = ws.cell(row=i, column=6, value=round(float(row[2]), 2))
        c.number_format = "#,##0"
        c.alignment = Alignment(horizontal="center")
        if i % 2 == 0:
            for col in range(4, 7):
                ws.cell(row=i, column=col).fill = PatternFill("solid", fgColor=SAND)

    # charts
    row0 = 31  # first row of the tables under the charts
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "إجمالي المبيعات الشهرية"
    chart.y_axis.title = "المبيعات"
    chart.x_axis.title = "الشهر"
    chart.height = 8.0
    chart.width = 11.0
    chart.legend = None
    data = Reference(ws, min_col=6, min_row=5, max_row=5 + len(monthly))
    cats = Reference(ws, min_col=4, min_row=6, max_row=5 + len(monthly))
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.series[0].graphicalProperties.solidFill = "2E8B9B"
    ws.add_chart(chart, "A13")

    chart2 = BarChart()
    chart2.type = "bar"
    chart2.style = 10
    chart2.title = "أعلى 6 عملاء بالمبيعات"
    chart2.height = 8.0
    chart2.width = 11.0
    chart2.legend = None
    data2 = Reference(ws, min_col=3, min_row=row0 + 1, max_row=row0 + 1 + len(top_customers))
    cats2 = Reference(ws, min_col=1, min_row=row0 + 2, max_row=row0 + 1 + len(top_customers))
    chart2.add_data(data2, titles_from_data=True)
    chart2.set_categories(cats2)
    chart2.x_axis.scaling.orientation = "maxMin"  # biggest customer on top
    chart2.series[0].graphicalProperties.solidFill = GOLD
    ws.add_chart(chart2, "D13")

    # tables below the charts
    ws.cell(row=row0, column=1, value="أعلى العملاء").font = Font(bold=True, size=12, color=TEAL)
    for j, head in enumerate(["العميل", "عدد الفواتير", "إجمالي المبيعات"], start=1):
        ws.cell(row=row0 + 1, column=j, value=head)
    style_header(ws, row0 + 1, 1, 3)
    for i, row in enumerate(top_customers.itertuples(index=False), start=row0 + 2):
        ws.cell(row=i, column=1, value=row[0])
        ws.cell(row=i, column=2, value=int(row[1])).alignment = Alignment(horizontal="center")
        c = ws.cell(row=i, column=3, value=round(float(row[2]), 2))
        c.number_format = "#,##0"
        c.alignment = Alignment(horizontal="center")
        if i % 2 == 0:
            for col in range(1, 4):
                ws.cell(row=i, column=col).fill = PatternFill("solid", fgColor=SAND)

    ws.cell(row=row0, column=4, value="المنتجات").font = Font(bold=True, size=12, color=TEAL)
    for j, head in enumerate(["المنتج", "الكمية", "إجمالي المبيعات"], start=4):
        ws.cell(row=row0 + 1, column=j, value=head)
    style_header(ws, row0 + 1, 4, 6)
    for i, row in enumerate(products.itertuples(index=False), start=row0 + 2):
        ws.cell(row=i, column=4, value=row[0])
        ws.cell(row=i, column=5, value=int(row[1])).alignment = Alignment(horizontal="center")
        c = ws.cell(row=i, column=6, value=round(float(row[2]), 2))
        c.number_format = "#,##0"
        c.alignment = Alignment(horizontal="center")
        if i % 2 == 0:
            for col in range(4, 7):
                ws.cell(row=i, column=col).fill = PatternFill("solid", fgColor=SAND)

    row1 = row0 + 2 + max(len(top_customers), len(products)) + 1
    ws.cell(row=row1, column=1, value="حالات الفواتير").font = Font(bold=True, size=12, color=TEAL)
    for j, head in enumerate(["الحالة", "عدد الفواتير", "إجمالي المبيعات"], start=1):
        ws.cell(row=row1 + 1, column=j, value=head)
    style_header(ws, row1 + 1, 1, 3)
    for i, row in enumerate(status.itertuples(index=False), start=row1 + 2):
        ws.cell(row=i, column=1, value=row[0])
        ws.cell(row=i, column=2, value=int(row[1])).alignment = Alignment(horizontal="center")
        c = ws.cell(row=i, column=3, value=round(float(row[2]), 2))
        c.number_format = "#,##0"
        c.alignment = Alignment(horizontal="center")
        if i % 2 == 0:
            for col in range(1, 4):
                ws.cell(row=i, column=col).fill = PatternFill("solid", fgColor=SAND)

    for col, width in zip("ABCDEF", (32, 14, 18, 30, 14, 18)):
        ws.column_dimensions[col].width = width

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.print_area = f"A1:F{row1 + 1 + len(status)}"
    ws.row_breaks.append(Break(id=row0 - 1))

    # ---------------- cleaned data ----------------
    ds = wb.create_sheet("البيانات النظيفة")
    ds.sheet_view.rightToLeft = True
    ds.sheet_properties.tabColor = "2E8B9B"
    headers = [COLUMNS[k] for k in ("invoice", "date", "customer", "city", "product",
                                    "qty", "price", "total", "rep", "status")]
    for j, head in enumerate(headers, start=1):
        ds.cell(row=1, column=j, value=head)
    style_header(ds, 1, 1, len(headers))
    for i, row in enumerate(df.itertuples(index=False), start=2):
        ds.cell(row=i, column=1, value=row[0])
        c = ds.cell(row=i, column=2, value=row[1])
        c.number_format = "yyyy-mm-dd"
        ds.cell(row=i, column=3, value=row[2])
        ds.cell(row=i, column=4, value=row[3])
        ds.cell(row=i, column=5, value=row[4])
        ds.cell(row=i, column=6, value=int(row[5]))
        c = ds.cell(row=i, column=7, value=float(row[6]))
        c.number_format = "#,##0.00"
        c = ds.cell(row=i, column=8, value=float(row[7]))
        c.number_format = "#,##0.00"
        ds.cell(row=i, column=9, value=row[8])
        ds.cell(row=i, column=10, value=row[9])
        if i % 2 == 0:
            for col in range(1, len(headers) + 1):
                ds.cell(row=i, column=col).fill = PatternFill("solid", fgColor=SAND)
    for col, width in zip("ABCDEFGHIJ", (17, 12, 26, 14, 18, 9, 12, 13, 16, 11)):
        ds.column_dimensions[col].width = width
    ds.freeze_panes = "A2"
    ds.auto_filter.ref = f"A1:J{len(df) + 1}"
    ds.page_setup.orientation = "landscape"
    ds.page_setup.fitToWidth = 1
    ds.page_setup.fitToHeight = 0
    ds.sheet_properties.pageSetUpPr.fitToPage = True
    ds.print_title_rows = "1:1"
    ds.page_margins.left = ds.page_margins.right = 0.4

    # ---------------- change log ----------------
    ls = wb.create_sheet("سجل التغييرات")
    ls.sheet_view.rightToLeft = True
    ls.sheet_properties.tabColor = GREY
    ls.merge_cells("A1:B1")
    ls["A1"] = "سجل التغييرات — ماذا صلّح السكربت في هذا الملف"
    ls["A1"].font = Font(bold=True, size=13, color=TEAL)
    ls["A1"].alignment = Alignment(horizontal="center")
    ls["A3"] = "التغيير"
    ls["B3"] = "العدد"
    style_header(ls, 3, 1, 2)
    for i, (label, count, note) in enumerate(log.entries, start=4):
        ls.cell(row=i, column=1, value=label + (f" — {note}" if note else ""))
        ls.cell(row=i, column=2, value=count).alignment = Alignment(horizontal="center")
        if i % 2 == 0:
            for col in (1, 2):
                ls.cell(row=i, column=col).fill = PatternFill("solid", fgColor=SAND)
    ls.column_dimensions["A"].width = 62
    ls.column_dimensions["B"].width = 10

    wb.save(path)
    return {
        "total_sales": total_sales,
        "invoice_count": invoice_count,
        "customer_count": customer_count,
        "return_rate": return_rate,
        "monthly": monthly,
        "top_customers": top_customers,
        "products": products,
    }


# --------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Clean a messy monthly sales file and build a report workbook.")
    parser.add_argument("--input", "-i", default="sales_raw.xlsx")
    parser.add_argument("--output", "-o", default="sales_report.xlsx")
    parser.add_argument("--log", "-l", default="change_log.txt")
    args = parser.parse_args()

    log = ChangeLog()
    df = clean(args.input, log)
    stats = write_report(df, args.output, log)

    log.print()
    print()
    print("الملخص")
    print("-" * 46)
    print(f"  إجمالي المبيعات: {money(stats['total_sales'])}")
    print(f"  عدد الفواتير: {stats['invoice_count']}")
    print(f"  عدد العملاء: {stats['customer_count']}")
    print(f"  نسبة المرتجعات: {stats['return_rate']:.1f}%")
    print("-" * 46)
    print(f"التقرير: {args.output}")

    with open(args.log, "w", encoding="utf-8") as fh:
        fh.write("سجل التغييرات — sales_raw.xlsx -> sales_report.xlsx\n\n")
        for line in log.lines():
            fh.write(line + "\n")
        fh.write(f"\nإجمالي المبيعات: {money(stats['total_sales'])}\n")
        fh.write(f"عدد الفواتير: {stats['invoice_count']}\n")
        fh.write(f"عدد العملاء: {stats['customer_count']}\n")


if __name__ == "__main__":
    main()
