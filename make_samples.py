"""Makes 3 sample files in the 'samples' folder: an Excel quotation, a Word invoice and a PDF quotation.
Some calculations are wrong on purpose so the app has something to find."""
from pathlib import Path

from docx import Document
from openpyxl import Workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

OUT = Path(__file__).parent / "samples"
OUT.mkdir(exist_ok=True)

ITEMS = [  # description, unit, qty, rate
    ("24 way TPN distribution board", "No.", 6, 3650),
    ("1P 20A MCB, 10kA", "No.", 120, 31),
    ("4C x 16 mm2 Cu/XLPE/SWA cable", "m", 450, 55),
    ("12W LED recessed downlight", "No.", 380, 120),
    ("13A twin switched socket outlet point", "No.", 240, 170),
    ("Cat6 data outlet point", "No.", 90, 330),
    ("Earth pit with copper bonded rod", "No.", 4, 1350),
]


def lines(mistakes):
    """mistakes: {line number: wrong amount}"""
    rows = []
    for i, (d, u, q, r) in enumerate(ITEMS, start=1):
        rows.append([i, d, u, q, r, mistakes.get(i, q * r)])
    return rows


# ---- Excel quotation: 2 line mistakes (line 3: typing mistake, line 5: extra zero)
wb = Workbook()
ws = wb.active
ws.title = "Quotation"
ws.append(["ABC Electrical Contracting"])
ws.append(["Quotation No. Q-1001"])
ws.append([])
ws.append(["S. No.", "Description", "Unit", "Qty", "Unit Rate", "Amount"])
rows = lines({3: 24570, 5: 408000})
for row in rows:
    ws.append(row)
subtotal = sum(r[5] for r in rows)
discount = round(subtotal * 0.05, 2)
after = subtotal - discount
vat = round(after * 0.15, 2)
ws.append([])
ws.append(["", "Subtotal", "", "", "", subtotal])
ws.append(["", "Discount 5%", "", "", "", discount])
ws.append(["", "Total after discount", "", "", "", after])
ws.append(["", "VAT 15%", "", "", "", vat])
ws.append(["", "Grand Total", "", "", "", after + vat])
wb.save(OUT / "quotation_Q-1001.xlsx")

# ---- Word invoice: lines correct, VAT and grand total wrong
doc = Document()
doc.add_heading("Invoice INV-2002", level=1)
doc.add_paragraph("XYZ Trading Est.")
table = doc.add_table(rows=1, cols=6)
table.style = "Table Grid"
for c, h in enumerate(["No.", "Description", "Unit", "Quantity", "Rate", "Amount"]):
    table.rows[0].cells[c].text = h
rows = lines({})
for row in rows:
    cells = table.add_row().cells
    for c, v in enumerate(row):
        cells[c].text = f"{v:,.2f}" if c >= 3 else str(v)
subtotal = sum(r[5] for r in rows)
doc.add_paragraph(f"Subtotal: {subtotal:,.2f}")
doc.add_paragraph(f"VAT 15%: {subtotal * 0.05:,.2f}")
doc.add_paragraph(f"Grand Total: {subtotal * 1.05:,.2f}")
doc.save(OUT / "invoice_INV-2002.docx")

# ---- PDF quotation: everything correct
rows = lines({})
subtotal = sum(r[5] for r in rows)
data = [["No.", "Description", "Unit", "Qty", "Rate", "Amount"]]
data += [[str(r[0]), r[1], r[2], f"{r[3]:,}", f"{r[4]:,.2f}", f"{r[5]:,.2f}"] for r in rows]
data += [["", "Subtotal", "", "", "", f"{subtotal:,.2f}"],
         ["", "VAT 15%", "", "", "", f"{subtotal * 0.15:,.2f}"],
         ["", "Grand Total", "", "", "", f"{subtotal * 1.15:,.2f}"]]
t = Table(data)
t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.grey), ("FONTSIZE", (0, 0), (-1, -1), 8),
                       ("ALIGN", (3, 1), (-1, -1), "RIGHT")]))
styles = getSampleStyleSheet()
SimpleDocTemplate(str(OUT / "quotation_Q-1003.pdf"), pagesize=A4).build(
    [Paragraph("Quotation Q-1003", styles["Title"]), Spacer(1, 12), t])
print("Sample files made in", OUT)