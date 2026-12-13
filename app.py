"""Calculation Checker: upload Excel, Word or PDF quotations/invoices/BOQs and check every calculation."""
import re
from io import BytesIO
from pathlib import Path

import pandas as pd
import pdfplumber
import streamlit as st
from docx import Document
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from xml.sax.saxutils import escape

st.set_page_config(page_title="Calculation Checker", page_icon="🧮", layout="wide")

HERE = Path(__file__).parent
RED, GREEN, YELLOW = "#ffd6d6", "#d9f2e3", "#fff3c4"
NAN = float("nan")
NUMBER = re.compile(r"\(?-?\d[\d,]*\.?\d*\)?")


# ---------------------------------------------------------------- 1. Reading the files
def to_number(value):
    """'1,250.50 SAR' -> 1250.5 ; '(200)' -> -200 ; text -> None"""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return None if pd.isna(value) else float(value)
    text = str(value).replace("SAR", "").replace("SR", "").replace(",", "").replace(" ", "").strip()
    negative = text.startswith("(") and text.endswith(")")
    text = text.strip("()")
    if not re.fullmatch(r"-?\d+(\.\d+)?", text):
        return None
    return -float(text) if negative else float(text)


def numbers_in(text):
    """All numbers written in a piece of text, except percentages."""
    found = []
    for m in NUMBER.finditer(text):
        after = text[m.end():m.end() + 2]
        if "%" in after:
            continue
        n = to_number(m.group())
        if n is not None:
            found.append(n)
    return found


def read_excel(data):
    """Every sheet becomes one table. Each cell keeps its Excel address (e.g. E12)."""
    wb = load_workbook(BytesIO(data), data_only=True)
    tables = []
    for ws in wb.worksheets:
        rows = [[c.value for c in row] for row in ws.iter_rows()]
        where = [[f"{ws.title}!{get_column_letter(c + 1)}{r + 1}" for c in range(len(row))]
                 for r, row in enumerate(rows)]
        tables.append({"rows": rows, "where": where})
    return tables, []


def read_word(data):
    doc = Document(BytesIO(data))
    tables = []
    for t, table in enumerate(doc.tables, start=1):
        rows = [[cell.text.strip() for cell in row.cells] for row in table.rows]
        where = [[f"Table {t}, row {r + 1}"] * len(row) for r, row in enumerate(rows)]
        tables.append({"rows": rows, "where": where})
    lines = [(p.text.strip(), f"Paragraph {i}") for i, p in enumerate(doc.paragraphs, start=1) if p.text.strip()]
    return tables, lines


def read_pdf(data):
    tables, lines = [], []
    with pdfplumber.open(BytesIO(data)) as pdf:
        for p, page in enumerate(pdf.pages, start=1):
            for t, table in enumerate(page.extract_tables(), start=1):
                rows = [[(c or "").replace("\n", " ").strip() for c in row] for row in table]
                where = [[f"Page {p}, table {t}, row {r + 1}"] * len(row) for r, row in enumerate(rows)]
                tables.append({"rows": rows, "where": where, "pdf": True})
            for line in (page.extract_text() or "").splitlines():
                lines.append((line.strip(), f"Page {p}, text"))
    return tables, lines


# ---------------------------------------------------------------- 2. Finding lines and totals
def find_header(rows):
    """Row that has Qty, Rate and Amount headings -> {name: column number}.
    A heading can be split over 2-3 lines (e.g. 'Unit' / 'Price' / '(SAR)'), so those lines are joined too."""
    for span in (1, 2, 3):
        for r in range(min(len(rows), 40)):
            joined = [" ".join(str(rows[k][c] or "") for k in range(r, min(r + span, len(rows))) if c < len(rows[k]))
                      for c in range(max(len(x) for x in rows[r:r + span]))]
            cols = header_columns(joined)
            if cols:
                return r + span - 1, cols
    return None, None


def header_columns(row):
    """Column numbers of Qty, Rate, Amount (and Description) in one heading row, or None."""
    cols = {}
    for c, cell in enumerate(row):
        low = str(cell or "").strip().lower()
        if not low:
            continue
        if ("qty" in low or "quant" in low) and "qty" not in cols:
            cols["qty"] = c
        elif ("rate" in low or "price" in low) and "total" not in low and "amount" not in low and "rate" not in cols:
            cols["rate"] = c
        elif ("amount" in low or "total" in low or "value" in low) and "amount" not in cols:
            cols["amount"] = c
        elif ("desc" in low or "item" in low or "particular" in low) and "desc" not in cols:
            cols["desc"] = c
    return cols if {"qty", "rate", "amount"} <= cols.keys() else None


def total_kind(text, vat_seen):
    """Which total a row is (subtotal, discount, vat ...). A total row has a short label, such as 'VAT 15%'.
    Long lines like 'Building type: Hotel, Discount (%): 0.0, VAT (%): 15.0' are information, not totals."""
    low = label_of(text).lower()
    if not low or len(low.split()) > 6:
        return None
    if "grand total" in low or "net total" in low or "total payable" in low or "total amount" in low:
        return "grand"
    if "after discount" in low or "net amount" in low:
        return "after_discount"
    if "sub total" in low or "subtotal" in low or "sub-total" in low:
        return "subtotal"
    if "discount" in low:
        return "discount"
    if "vat" in low or "tax" in low:
        return "vat"
    if re.search(r"\btotal\b", low):
        return "grand" if vat_seen else "subtotal"
    return None


def label_of(text):
    """'Subtotal: 171,870.00' -> 'Subtotal' (keeps '15%')"""
    words = [w for w in text.split() if to_number(w) is None or w.endswith("%")]
    return " ".join(words).strip(" :-")


def percent_in(text):
    m = re.search(r"(\d+(?:\.\d+)?)\s*%", text)
    return float(m.group(1)) if m else None


def extract(tables, lines):
    """-> list of BOQ lines and dict of totals, each with where it was found"""
    items, totals = [], {}
    for table in tables:
        rows, where = table["rows"], table["where"]
        h, cols = find_header(rows)
        if h is None:
            continue
        used = set(cols.values())
        for r in range(h + 1, len(rows)):
            row = rows[r]

            def find(name):
                """Column of this value. In PDFs a number can sit 1-2 columns away from its heading."""
                c = cols.get(name)
                if c is None:
                    return None
                steps = (0, -1, 1, -2, 2) if table.get("pdf") else (0,)
                for s in steps:
                    k = c + s
                    if 0 <= k < len(row) and (s == 0 or k not in used) and str(row[k] or "").strip():
                        return k
                return None

            get = lambda name: row[find(name)] if find(name) is not None else None
            qty, rate, amount = to_number(get("qty")), to_number(get("rate")), to_number(get("amount"))
            text = " ".join(str(c) for c in row if c is not None and str(c).strip())
            kind = total_kind(text, "vat" in totals)
            if qty is not None and rate is not None and kind is None:
                if amount is None:
                    continue
                desc = get("desc")
                items.append({"desc": str(desc or "").strip(), "qty": qty, "rate": rate, "amount": amount,
                              "where": where[r][cols["amount"]]})
            elif kind and kind not in totals:
                value = amount if amount is not None else (numbers_in(text) or [None])[-1]
                if value is not None:
                    totals[kind] = {"label": label_of(text), "value": abs(value), "pct": percent_in(text),
                                    "where": where[r][cols["amount"]] if amount is not None else where[r][0]}
    # Totals written as plain text (Word paragraphs, PDF text) if not found inside a table
    for text, where in lines:
        kind = total_kind(text, "vat" in totals)
        nums = numbers_in(text)
        if kind and kind not in totals and nums:
            totals[kind] = {"label": label_of(text), "value": abs(nums[-1]), "pct": percent_in(text), "where": where}
    return items, totals


# ---------------------------------------------------------------- 3. Checking
def check(items, totals, tol, vat_rate):
    """Each written number is compared with the right answer worked out from the numbers before it."""
    rows = []

    def add(where, desc, qty, rate, written, correct, kind):
        diff = written - correct
        if abs(diff) <= tol:
            status = "Correct"
        elif kind == "line" and abs(diff) <= abs(qty) * 0.005 + tol:
            status = "Rounding"      # the rate is shown rounded to 2 decimals, e.g. 1,614.406 shown as 1,614.41
        else:
            status = "Wrong"
        rows.append({"Where": where, "Description": desc, "Qty": qty, "Rate": rate, "In file": written,
                     "Correct": round(correct, 2), "Difference": round(diff, 2) + 0.0,
                     "Diff %": round(diff / correct * 100, 2) + 0.0 if correct else 0.0,
                     "Status": status, "Kind": kind})

    for it in items:
        add(it["where"], it["desc"], it["qty"], it["rate"], it["amount"], it["qty"] * it["rate"], "line")

    written = {k: v["value"] for k, v in totals.items()}
    sub_w = written.get("subtotal", sum(it["amount"] for it in items))
    if "subtotal" in totals:
        add(totals["subtotal"]["where"], totals["subtotal"]["label"], NAN, NAN, sub_w,
            sum(it["amount"] for it in items), "total")

    disc_w = written.get("discount", 0.0)
    disc_pct = totals.get("discount", {}).get("pct")
    if "discount" in totals and disc_pct is not None:
        add(totals["discount"]["where"], totals["discount"]["label"], NAN, NAN, disc_w, sub_w * disc_pct / 100,
            "total")
    elif "discount" in totals:                    # a lump-sum discount (no %) cannot be checked, only shown
        rows.append({"Where": totals["discount"]["where"], "Description": totals["discount"]["label"], "Qty": NAN,
                     "Rate": NAN, "In file": disc_w, "Correct": NAN, "Difference": NAN, "Diff %": NAN,
                     "Status": "Not checked (no %)", "Kind": "total"})

    base_w = written.get("after_discount", sub_w - disc_w)
    if "after_discount" in totals:
        add(totals["after_discount"]["where"], totals["after_discount"]["label"], NAN, NAN, base_w,
            sub_w - disc_w, "total")

    vat_pct = totals.get("vat", {}).get("pct") or vat_rate
    if "vat" in totals:
        add(totals["vat"]["where"], totals["vat"]["label"], NAN, NAN, written["vat"], base_w * vat_pct / 100,
            "total")

    if "grand" in totals:
        add(totals["grand"]["where"], totals["grand"]["label"], NAN, NAN, written["grand"],
            base_w + written.get("vat", 0.0), "total")

    # The right grand total if every number in the file were correct (rounding lines keep the file's amount)
    line_status = [r["Status"] for r in rows[:len(items)]]
    sub_c = sum(it["qty"] * it["rate"] if s == "Wrong" else it["amount"] for it, s in zip(items, line_status))
    disc_c = sub_c * disc_pct / 100 if disc_pct is not None else disc_w
    vat_c = (sub_c - disc_c) * vat_pct / 100 if "vat" in totals else 0.0
    correct_total = sub_c - disc_c + vat_c
    file_total = written.get("grand", written.get("subtotal", sum(it["amount"] for it in items)))
    return pd.DataFrame(rows), file_total, correct_total


def check_file(name, data, tol, vat_rate):
    ext = name.lower().rsplit(".", 1)[-1]
    kind = {"xlsx": "Excel", "xlsm": "Excel", "docx": "Word", "pdf": "PDF"}.get(ext)
    result = {"File": name, "Type": kind or ext.upper()}
    try:
        reader = {"Excel": read_excel, "Word": read_word, "PDF": read_pdf}[kind]
        items, totals = extract(*reader(data))
    except Exception as error:
        return {**result, "error": "Could not read the file. It may be damaged or password-protected."}
    if not items:
        return {**result, "error": "No table with Qty, Rate and Amount columns was found."}
    table, file_total, correct_total = check(items, totals, tol, vat_rate)
    wrong = (table["Status"] == "Wrong").sum()
    rounding = (table["Status"] == "Rounding").sum()
    return {**result, "table": table, "lines": len(items), "wrong": int(wrong), "rounding": int(rounding),
            "file_total": file_total, "correct_total": round(correct_total, 2), "difference": round(file_total - correct_total, 2)}


def upload_no(r):
    """'3 of 5' = this file is number 3 of the 5 files in the upload list."""
    return f"{r.get('No', '')} of {r['Of']}" if r.get("Of") else str(r.get("No", ""))


def status_of(r):
    """Status text and colour for one checked file."""
    if "error" in r:
        return r["error"], "#b3261e"
    if r["wrong"]:
        return f"{r['wrong']} mistake(s)", "#b3261e"
    if r.get("rounding"):
        return f"All correct ({r['rounding']} rounding)", "#a06a00"
    return "All correct", "#1e7b45"


def summary_table(results):
    rows = []
    for r in results:
        if "error" in r:
            rows.append({"Upload no.": upload_no(r), "File": r["File"], "Type": r["Type"], "Lines checked": 0, "Mistakes": None,
                         "Total in file": None, "Correct total": None, "Difference": None, "Result": r["error"]})
        else:
            rows.append({"Upload no.": upload_no(r), "File": r["File"], "Type": r["Type"], "Lines checked": r["lines"], "Mistakes": r["wrong"],
                         "Total in file": r["file_total"], "Correct total": r["correct_total"],
                         "Difference": r["difference"],
                         "Result": (f"{r['wrong']} mistake(s)" if r["wrong"] else "All correct" +
                                    (f" ({r['rounding']} rounding)" if r["rounding"] else ""))})
    return pd.DataFrame(rows)


# ---------------------------------------------------------------- 4. Reports
SHOW = ["Where", "Description", "Qty", "Rate", "In file", "Correct", "Difference", "Diff %", "Status"]


def make_excel(results, summary):
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    head_fill, bold = PatternFill("solid", fgColor="1F4E79"), Font(bold=True, color="FFFFFF")
    yellow = PatternFill("solid", fgColor="FFF3C4")
    red, green, red_font = PatternFill("solid", fgColor="FFD6D6"), PatternFill("solid", fgColor="D9F2E3"), \
        Font(bold=True, color="C00000")

    def write(sheet, df, status_col):
        sheet.append(list(df.columns))
        for cell in sheet[1]:
            cell.fill, cell.font = head_fill, bold
        for values in df.itertuples(index=False):
            sheet.append([None if (isinstance(v, float) and pd.isna(v)) else v for v in values])
            row = sheet.max_row
            status = str(values[status_col])
            bad = status == "Wrong" or ("mistake" in status) or status.startswith("No table") or status.startswith(
                "Could not")
            for cell in sheet[row]:
                if bad:
                    cell.fill = red
            soft = status.startswith(("Rounding", "Not checked")) or "rounding" in status
            sheet.cell(row, status_col + 1).fill = red if bad else yellow if soft else green
        for c, col in enumerate(df.columns, start=1):
            width = max([len(str(col))] + [len(str(v)) for v in df[col].tolist()])
            sheet.column_dimensions[get_column_letter(c)].width = min(max(10, width + 2), 60)
            if col in ("Qty", "Rate", "In file", "Correct", "Difference", "Total in file", "Correct total"):
                for (cell,) in sheet.iter_rows(min_row=2, min_col=c, max_col=c):
                    cell.number_format = "#,##0.00"
        sheet.freeze_panes = "A2"

    write(ws, summary, list(summary.columns).index("Result"))
    used = {"Summary"}
    for r in results:
        if "table" not in r:
            continue
        title = (f"{r.get('No', '')}_" + re.sub(r"[\[\]:*?/\\]", "_", Path(r["File"]).stem))[:28]
        while title in used:
            title = title[:26] + str(len(used))
        used.add(title)
        sheet = wb.create_sheet(title)
        df = r["table"][SHOW]
        write(sheet, df, SHOW.index("Status"))
        for row in range(2, sheet.max_row + 1):          # the wrong number itself in bold red
            if sheet.cell(row, SHOW.index("Status") + 1).value == "Wrong":
                sheet.cell(row, SHOW.index("In file") + 1).font = red_font
        sheet.append([])
        sheet.append(["Total in file", r["file_total"]])
        sheet.append(["Correct total", r["correct_total"]])
        sheet.append(["Difference", r["difference"]])
        for row in range(sheet.max_row - 2, sheet.max_row + 1):
            sheet.cell(row, 1).font = Font(bold=True)
            sheet.cell(row, 2).number_format = "#,##0.00"
            sheet.cell(row, 2).alignment = Alignment(horizontal="right")
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def make_pdf(results, summary):
    styles = getSampleStyleSheet()
    small = styles["BodyText"].clone("small", fontSize=7.5, leading=9)
    out = BytesIO()
    doc = SimpleDocTemplate(out, pagesize=landscape(A4), leftMargin=12 * mm, rightMargin=12 * mm,
                            topMargin=12 * mm, bottomMargin=14 * mm, title="Calculation check report")
    base = [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 7.5), ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#B0B7C3")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]
    money = lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v)) else f"{v:,.2f}"

    def table(df, widths, status_col, money_cols):
        data = [list(df.columns)]
        style = list(base)
        for i, values in enumerate(df.itertuples(index=False), start=1):
            row = []
            for c, v in enumerate(values):
                if df.columns[c] in money_cols:
                    row.append(money(v))
                else:
                    row.append(Paragraph(escape("" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)),
                                         small))
            data.append(row)
            status = str(values[status_col])
            bad = status == "Wrong" or "mistake" in status or status.startswith(("No table", "Could not"))
            if bad:
                style.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor(RED)))
            soft = status.startswith(("Rounding", "Not checked")) or "rounding" in status
            style.append(("BACKGROUND", (status_col, i), (status_col, i),
                          colors.HexColor(RED if bad else YELLOW if soft else GREEN)))
        for c, col in enumerate(df.columns):
            if col in money_cols:
                style.append(("ALIGN", (c, 1), (c, -1), "RIGHT"))
        t = Table(data, colWidths=[w * mm for w in widths], repeatRows=1)
        t.setStyle(TableStyle(style))
        return t

    story = [Paragraph("Calculation Check Report", styles["Title"]),
             Paragraph(f"{len(results)} file(s) checked. Red rows have a wrong calculation.", styles["BodyText"]),
             Spacer(1, 4 * mm),
             table(summary, [10, 52, 15, 20, 18, 30, 30, 28, 70], 8,
                   ["Total in file", "Correct total", "Difference"])]
    for r in results:
        if "table" not in r:
            continue
        story += [PageBreak(), Paragraph(escape(f"{r.get('No', '')}. {r['File']}"), styles["Heading2"]),
                  table(r["table"][SHOW], [38, 72, 15, 20, 25, 25, 22, 15, 18], SHOW.index("Status"),
                        ["Qty", "Rate", "In file", "Correct", "Difference", "Diff %"]),
                  Spacer(1, 3 * mm),
                  Paragraph(f"<b>Total in file:</b> {money(r['file_total'])} &nbsp;&nbsp; "
                            f"<b>Correct total:</b> {money(r['correct_total'])} &nbsp;&nbsp; "
                            f"<b>Difference:</b> {money(r['difference'])}", styles["BodyText"])]

    def footer(canvas, d):
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(colors.grey)
        canvas.drawString(12 * mm, 7 * mm, "Calculation Checker")
        canvas.drawRightString(landscape(A4)[0] - 12 * mm, 7 * mm, f"Page {d.page}")

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return out.getvalue()


# ---------------------------------------------------------------- 5. The app
KINDS = {"xlsx": "Excel", "xlsm": "Excel", "docx": "Word", "pdf": "PDF"}
MAX_FILES = 10
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def size_text(n_bytes):
    return f"{n_bytes / 1024:,.1f} KB" if n_bytes < 1024 * 1024 else f"{n_bytes / 1024 / 1024:,.1f} MB"


@st.cache_data(show_spinner=False)
def upload_status(name, data):
    """Quick check right after upload: can the file be read, and does it have a Qty/Rate/Amount table?"""
    r = check_file(name, data, 0.01, 15.0)
    return {"ok": "error" not in r, "type": KINDS.get(Path(name).suffix.lower().lstrip("."), "?"),
            "size": size_text(len(data)), "lines": r.get("lines", 0), "error": r.get("error", "")}


def as_text(df, money, whole=(), percent=()):
    """Numbers as tidy text for the screen: 1,234.50 ; empty cells stay empty (not 'None')."""
    out = df.copy()
    for col in out.columns:
        fmt = "{:,.2f}" if col in money else "{:,.0f}" if col in whole else "{:.2f}%" if col in percent else None
        if fmt:
            out[col] = [("" if v is None or v == "" or pd.isna(v) else fmt.format(v)) for v in out[col]]
    return out


def colour_summary(row):
    colour = GREEN if row["Status"] == "All correct" else YELLOW if row["Status"].startswith("All correct") else RED
    return [f"background-color: {colour}" if c == "Status" else "" for c in row.index]


def show_summary(summary):
    shown = as_text(summary, ["Total in file", "Correct total", "Difference"], ["Lines checked", "Mistakes"])
    st.dataframe(shown.rename(columns={"Result": "Status"}).style.apply(colour_summary, axis=1),
                 hide_index=True, width="stretch")
    st.caption("Upload no. = the row number of this file in the upload list (3 of 5 = the 3rd of 5 files).")


def make_reports(results):
    """Excel and PDF report (bytes) for these results."""
    s = summary_table(results)
    return make_excel(results, s), make_pdf(results, s)


def download_pair(xlsx, pdf, key, place_a, place_b):
    place_a.download_button(f"Download Excel ({size_text(len(xlsx))})", xlsx, f"calculation_check_{key}.xlsx",
                            mime=XLSX, key=f"x_{key}", width="stretch")
    place_b.download_button(f"Download PDF ({size_text(len(pdf))})", pdf, f"calculation_check_{key}.pdf",
                            mime="application/pdf", key=f"p_{key}", width="stretch")


STYLE = """
<style>
.stApp {background: #f4f7fb;}
.block-container {padding-top: 2rem;}
.hero {background: linear-gradient(120deg, #1f4e79 0%, #2e86de 55%, #22a6b3 100%); color: white;
       border-radius: 22px; padding: 26px 30px; margin-bottom: 18px;}
.hero h1 {color: white; margin: 0; font-size: 2.3rem;}
.hero p {color: #e8f2ff; margin: 6px 0 0; font-size: 1.02rem;}
h2 {color: #1f4e79 !important;}
[data-testid="stVerticalBlockBorderWrapper"] {border-radius: 18px !important; background: white;
       border: 1px solid #dde6f2 !important; box-shadow: 0 4px 14px rgba(31, 78, 121, 0.07);}
[data-testid="stMetric"] {background: #eef5ff; border-radius: 16px; padding: 12px 16px;}
[data-testid="stMetricValue"] {color: #1f4e79;}
[data-testid="stFileUploaderDropzone"] {border-radius: 14px; background: #f7faff; border: 1.5px dashed #9cc3ee;}
.stButton button, .stDownloadButton button {border-radius: 999px !important; font-weight: 600;}
.stButton button[kind="primary"] {background: linear-gradient(90deg, #2e86de, #22a6b3); border: none;}
.stButton button[kind="primary"]:hover {filter: brightness(1.08);}
[class*="st-key-x_"] button {background: #e7f6ec; color: #1e7b45; border: 1px solid #9fd8b4;}
[class*="st-key-p_"] button {background: #e8f1fc; color: #1f5fa8; border: 1px solid #a9c8ee;}
.upl-tag {background: #eef5ff; color: #1f4e79; border-radius: 999px; padding: 3px 12px; font-weight: 600;
       white-space: nowrap;}
[class*="st-key-del_"] button, [class*="st-key-bulk_del"] button {background: white; color: #b3261e; border: 1px solid #f2b2ad;}
[class*="st-key-check_all"] button {background: #fff4dc; color: #8a5a00; border: 1px solid #f4cf7c;}
[data-testid="stNumberInputContainer"], [data-testid="stNumberInput"] input {border-radius: 12px;}
[data-testid="stDataFrame"] {border-radius: 14px; overflow: hidden;}
.state {font-size: 0.95rem; font-weight: 500;}

/* ---- fit any screen: text, buttons and boxes grow and shrink with the window ---- */
html {font-size: clamp(13px, 0.45vw + 9px, 17px);}
.hero h1 {font-size: clamp(1.5rem, 2.4vw + 0.6rem, 2.6rem);}
.hero p {font-size: clamp(0.85rem, 0.5vw + 0.6rem, 1.1rem);}
.block-container {max-width: min(96vw, 1500px); padding-left: 2vw; padding-right: 2vw;}
/* rows of metrics and buttons wrap to the next line instead of squeezing */
[data-testid="stHorizontalBlock"] {flex-wrap: wrap; row-gap: 0.6rem;}
[data-testid="stColumn"]:has([data-testid="stMetric"]),
[data-testid="stColumn"]:has(.stDownloadButton),
[data-testid="stColumn"]:has(.stButton) {min-width: 170px;}
/* the upload table keeps its columns in line and scrolls sideways on a small screen */
.st-key-upload_table {overflow-x: auto; overflow-y: hidden;}
.st-key-upload_table [data-testid="stHorizontalBlock"] {min-width: 860px; flex-wrap: nowrap !important;}
.st-key-upload_table [data-testid="stColumn"] {min-width: 0 !important;}

/* ---- mouse: a blue arrow on the page, a hand on anything you can press, and soft hover effects ---- */
.stApp {cursor: url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='24' height='24'><path d='M3 2 L3 19 L8 14.5 L11.5 22 L14.5 20.7 L11 13.3 L17.5 13.3 Z' fill='%232e86de' stroke='white' stroke-width='1.6' stroke-linejoin='round'/></svg>") 3 2, auto;}
button, [role="checkbox"], label:has(input[type="checkbox"]), [data-testid="stFileUploaderDropzone"],
[data-testid="stCheckbox"] label, summary {cursor: pointer !important;}
input[type="number"], input[type="text"] {cursor: text !important;}
button:disabled {cursor: not-allowed !important; opacity: 0.55;}
.stButton button, .stDownloadButton button {transition: transform 0.15s ease, box-shadow 0.15s ease, filter 0.15s ease;}
.stButton button:not(:disabled):hover, .stDownloadButton button:hover {transform: translateY(-2px);
       box-shadow: 0 6px 16px rgba(46, 134, 222, 0.28); filter: brightness(1.05);}
.stButton button:not(:disabled):active, .stDownloadButton button:active {transform: translateY(0) scale(0.97);
       box-shadow: none;}
[class*="st-key-del_"] button:hover, [class*="st-key-bulk_del"] button:not(:disabled):hover {background: #b3261e !important;
       color: white !important; box-shadow: 0 6px 16px rgba(179, 38, 30, 0.3);}
[data-testid="stFileUploaderDropzone"] {transition: background 0.15s ease, border-color 0.15s ease;}
[data-testid="stFileUploaderDropzone"]:hover {background: #e6f1ff; border-color: #2e86de;}
.st-key-upload_table [data-testid="stHorizontalBlock"] {border-radius: 12px; transition: background 0.15s ease;
       padding: 2px 6px;}
.st-key-upload_table [data-testid="stHorizontalBlock"]:hover {background: #f0f6ff;}
/* every uploaded file sits in its own box, so row 1 and row 2 never look mixed */
[class*="st-key-urow_"] {min-width: 860px; background: #fbfdff; border: 1.5px solid #b9d1ee; border-radius: 14px;
       padding: 8px 6px; margin-top: 4px;}
[class*="st-key-urow_"]:hover {border-color: #2e86de; background: #f0f6ff;}
[data-testid="stVerticalBlockBorderWrapper"] {transition: box-shadow 0.2s ease, transform 0.2s ease;}
[data-testid="stVerticalBlockBorderWrapper"]:hover {box-shadow: 0 8px 22px rgba(31, 78, 121, 0.12);}
[data-testid="stMetric"] {transition: transform 0.15s ease, background 0.15s ease;}
[data-testid="stMetric"]:hover {transform: translateY(-2px); background: #e2eeff;}
[data-testid="stCheckbox"] label:hover span {color: #2e86de;}
</style>
"""
st.markdown(STYLE, unsafe_allow_html=True)
st.markdown('<div class="hero"><h1>🧮 Calculation Checker</h1>'
            '<p>Upload your file. Get a deep check of every calculation.</p></div>', unsafe_allow_html=True)


def state_text(place, colour, dot, text):
    """Status as plain coloured text with a dot, so it does not look like a button."""
    place.markdown(f'<span class="state" style="color:{colour}">{dot}&nbsp; {escape(text)}</span>',
                   unsafe_allow_html=True)

VAT_DEFAULT = 15.0  # used only when the file does not say the VAT %
st.session_state.setdefault("rows", 1)
st.session_state.setdefault("checked", {})  # No. -> {"sig": (name, size), "result": ..., "report": (xlsx, pdf)}
st.session_state.setdefault("all_report", None)


def refresh_all_report():
    done = [v["result"] for _, v in sorted(st.session_state.checked.items())]
    st.session_state.all_report = make_reports(done) if done else None


def check_one(n, name, data, total):
    tol = st.session_state.get(f"tol_{n}", 0.01)
    r = dict(check_file(name, data, tol, VAT_DEFAULT), No=n, Of=total)
    st.session_state.checked[n] = {"sig": (name, len(data)), "result": r,
                                   "report": make_reports([r]) if "table" in r else None}
    refresh_all_report()


def check_all(files):
    for n, name, data in files:
        check_one(n, name, data, len(files))


def delete_results(numbers):
    for n in numbers:
        st.session_state.checked.pop(n, None)
        st.session_state.pop(f"pick_{n}", None)
    refresh_all_report()


# ---- Step 1: upload, one numbered row per file
st.header("1. Upload files")
use_samples = st.checkbox("Use the sample files instead")
if use_samples:
    files = [(n, p.name, p.read_bytes()) for n, p in enumerate(sorted((HERE / "samples").glob("*")), start=1)]
else:
    files = []
    for i in range(st.session_state.rows):
        f = st.session_state.get(f"file_{i}")
        if f is not None:
            files.append((i + 1, f.name, f.getvalue()))

# a result is dropped as soon as the file in its row changes or is removed
now = {n: (name, len(data)) for n, name, data in files}
stale = [n for n, v in st.session_state.checked.items() if now.get(n) != v["sig"]]
if stale:
    delete_results(stale)

top_a, top_b = st.columns([5.6, 1.4], vertical_alignment="center")  # Check all sits on the right, above Check
top_a.markdown(f"### 📂 Files uploaded: {len(files)}")
top_b.button("✔ Check all files", key="check_all", disabled=not files, on_click=check_all, args=(files,),
             width="stretch")

WIDTHS = [0.35, 2.6, 0.65, 0.8, 0.8, 1.7, 1.1, 0.9]
with st.container(border=True, key="upload_table"):
    for col, title in zip(st.columns(WIDTHS), ["No.", "File", "Type", "Size", "Lines found", "Status",
                                               "Rounding allowed", "Check"]):
        col.markdown(f"**{title}**")
    n_rows = len(files) if use_samples else st.session_state.rows
    by_no = {n: (name, data) for n, name, data in files}
    for i in range(n_rows):
        n = i + 1
        cols = st.container(key=f"urow_{n}").columns(WIDTHS, vertical_alignment="center")  # own box per file
        cols[0].markdown(f"#### {n}")
        if use_samples:
            cols[1].write(f"📄 {by_no[n][0]}")
        else:
            cols[1].file_uploader(f"File {n}", type=list(KINDS), key=f"file_{i}", label_visibility="collapsed")
        cols[6].number_input("Rounding allowed", min_value=0.0, value=0.01, step=0.01, format="%.2f",
                             key=f"tol_{n}", label_visibility="collapsed")
        if n not in by_no:
            state_text(cols[5], "#7a8699", "○", "Waiting for a file")
            cols[7].button("✔ Check", key=f"chk_{n}", disabled=True, width="stretch")
            continue
        name, data = by_no[n]
        info = upload_status(name, data)
        cols[2].write(info["type"])
        cols[3].write(info["size"])
        cols[4].write(f"{info['lines']:,}" if info["ok"] else "-")
        if n in st.session_state.checked:
            state_text(cols[5], "#1f6fd1", "●", "Checked")
        elif info["ok"]:
            state_text(cols[5], "#1e7b45", "●", "Ready to check")
        else:
            state_text(cols[5], "#b3261e", "●", info["error"])
        cols[7].button("✔ Check", key=f"chk_{n}", type="primary", width="stretch",
                       on_click=check_one, args=(n, name, data, len(files)))
    # a new empty row appears as soon as the last row has a file
    if (not use_samples and st.session_state.get(f"file_{st.session_state.rows - 1}") is not None
            and st.session_state.rows < MAX_FILES):
        st.session_state.rows += 1
        st.rerun()

results = [v["result"] for _, v in sorted(st.session_state.checked.items())]
if not results:
    st.stop()

# ---- Step 2: results. All checked files first, then each file on its own
st.header("2. Result")
ok = [r for r in results if "table" in r]
m1, m2, m3, m4 = st.columns(4)
m1.metric("Files checked", f"{len(ok)} of {len(results)}")
m2.metric("Calculations checked", sum(len(r["table"]) for r in ok))
m3.metric("Mistakes found", sum(r["wrong"] for r in ok))
m4.metric("Total difference (all files)", f"{sum(abs(r['difference']) for r in ok):,.2f}")
a, b, _ = st.columns([1, 1, 2])
download_pair(*st.session_state.all_report, "all", a, b)
show_summary(summary_table(results))
st.caption("Difference = total in the file minus the correct total (if every calculation were right). "
           "A positive number means the file asks for more than it should.")

st.header("3. Detailed result of each file")
st.caption("Tick **Show details** to see a file's full details. To delete several results at once, tick the "
           "boxes on the far left, then press **Delete selected results**.")
picked = [r["No"] for r in results if st.session_state.get(f"pick_{r['No']}")]
st.button(f"🗑 Delete selected results ({len(picked)})", key="bulk_del", disabled=not picked,
          on_click=delete_results, args=(picked,))

for r in results:
    with st.container(border=True):
        text, colour = status_of(r)
        c_pick, c_name = st.columns([0.3, 7.7], vertical_alignment="center")
        c_pick.checkbox("Select", key=f"pick_{r['No']}", label_visibility="collapsed")
        c_name.markdown(f'<span class="upl-tag">Upload no. {upload_no(r)}</span>&nbsp;&nbsp; '
                        f'<b>{escape(r["File"])}</b>', unsafe_allow_html=True)
        st.markdown(f'Status: <span style="color:{colour}; font-weight:600">● {escape(text)}</span>',
                    unsafe_allow_html=True)

        st.write("")  # space, so the buttons below are not pressed by mistake
        c_show, c_x, c_p, _, c_del = st.columns([1.3, 1.6, 1.6, 1.5, 1.6], vertical_alignment="center")
        opened = c_show.checkbox("Show details", key=f"show_{r['No']}_{r['File']}", value=len(results) == 1)
        report = st.session_state.checked[r["No"]]["report"]
        if report:
            download_pair(*report, f"file{r['No']}", c_x, c_p)
        c_del.button("🗑 Delete this result", key=f"del_{r['No']}", width="stretch",
                     on_click=delete_results, args=([r["No"]],))
        if not opened:
            continue
        if "error" in r:
            st.warning(r["error"] + (" The file needs columns named like Qty, Rate and Amount."
                                     if r["error"].startswith("No table") else ""))
            continue
        a, b, c, d = st.columns(4)
        a.metric("Lines checked", r["lines"])
        b.metric("Total in file", f"{r['file_total']:,.2f}")
        c.metric("Correct total", f"{r['correct_total']:,.2f}")
        d.metric("Difference", f"{r['difference']:,.2f}")
        df = as_text(r["table"][SHOW], ["Qty", "Rate", "In file", "Correct", "Difference"], percent=["Diff %"])
        st.dataframe(df.style.apply(
            lambda row: [f"background-color: {RED}" if row["Status"] == "Wrong" else
                         f"background-color: {YELLOW}" if row["Status"] != "Correct" else "" for _ in row], axis=1),
            hide_index=True, width="stretch")
        st.caption("Red = wrong calculation. Yellow = rounding (a few halalas because the rate is shown rounded "
                   "to 2 decimals) or a value that cannot be checked.")
