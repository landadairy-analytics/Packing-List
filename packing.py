"""Packing List: διαβάζει το Word της σήμανσης και φτιάχνει PDF."""
import re
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

DIR = Path(__file__).parent
FONT_REG = DIR / "fonts" / "LiberationSans-Regular.ttf"
FONT_BOLD = DIR / "fonts" / "LiberationSans-Bold.ttf"
LOGO = DIR / "logo.png"
COMPANY = "LA DAIRY M IKE"
PALLET_KG_DEFAULT = 25.0


# ---------------------------------------------------------------- ανάγνωση του Word
def _to_date(text: str) -> date:
    m = re.search(r"(\d{1,2})[./](\d{1,2})[./](\d{4})", text)
    if not m:
        raise ValueError(text)
    d, mo, y = (int(x) for x in m.groups())
    return date(y, mo, d)


def _to_float(text: str) -> float:
    return float(str(text).strip().replace(",", "."))


def parse_label_docx(file) -> dict:
    """Επιστρέφει {"customer": str, "pallets": [{"no": int, "lots": [{product, prod, exp, lot, kg, cartons}]}]}.
    Πετάει ValueError με κατανοητό μήνυμα αν το αρχείο δεν είναι αρχείο σήμανσης."""
    doc = Document(file)
    pallets, customer, want_customer, cur = [], None, False, None
    for el in doc.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            t = Paragraph(el, doc._body).text.strip()
            if re.match(r"^PALLET\b", t, re.I):
                nums = re.findall(r"\d+", t)
                cur = {"no": int(nums[-1]) if nums else len(pallets) + 1, "lots": []}
                pallets.append(cur)
                want_customer = True
            elif want_customer and t:
                customer = customer or t
                want_customer = False
        elif tag == "tbl":
            tb = Table(el, doc._body)
            if len(tb.rows) < 3 or not tb.rows[0].cells[0].text.strip().lower().startswith("nr"):
                continue
            if cur is None:
                raise ValueError("Βρέθηκε πίνακας LOT πριν από τίτλο «PALLET».")
            lines = [p.text.strip() for p in tb.rows[1].cells[1].paragraphs if p.text.strip()]
            joined = "\n".join(lines)
            try:
                prod = _to_date(re.search(r"Production Date:\s*(.+)", joined).group(1))
                exp = _to_date(re.search(r"Expiry Date:\s*(.+)", joined).group(1))
                lot = re.search(r"Lot\.?\s*No\.?\s*(\S+)", joined).group(1)
                cur["lots"].append({
                    "product": lines[0], "prod": prod, "exp": exp, "lot": lot,
                    "kg": _to_float(tb.rows[1].cells[3].text),
                    "cartons": int(_to_float(tb.rows[2].cells[3].text)),
                })
            except (AttributeError, ValueError, IndexError):
                raise ValueError(f"Δεν μπόρεσα να διαβάσω ένα LOT της παλέτας {cur['no']}.")
    pallets = [p for p in pallets if p["lots"]]
    if not pallets:
        raise ValueError("Δεν βρέθηκαν παλέτες. Είναι αρχείο σήμανσης που δημιουργήθηκε από την εφαρμογή;")
    return {"customer": customer or "", "pallets": pallets}


# ---------------------------------------------------------------- υπολογισμοί
def compute_totals(pallets: list, pallet_kg: float = PALLET_KG_DEFAULT) -> dict:
    """pallets[i]["lots"][j] πρέπει να έχει και "box_g" (βάρος κουτιού σε γραμμάρια).
    Μικτό = καθαρό + κιβώτια × (γραμμάρια/1000) + παλέτες × βάρος παλέτας. Όλα σε κιλά."""
    net = sum(l["kg"] for p in pallets for l in p["lots"])
    cartons = sum(l["cartons"] for p in pallets for l in p["lots"])
    boxes_kg = sum(l["cartons"] * l["box_g"] / 1000 for p in pallets for l in p["lots"])
    n_pallets = len(pallets)
    return {"net": net, "cartons": cartons, "pallets": n_pallets, "boxes_kg": boxes_kg,
            "pallets_kg": n_pallets * pallet_kg, "gross": net + boxes_kg + n_pallets * pallet_kg}


def _num(x: float) -> str:
    return str(int(x)) if float(x).is_integer() else f"{x:.2f}".rstrip("0").rstrip(".").replace(".", ",")


def _kg2(x: float) -> str:
    return f"{x:.2f}".replace(".", ",")


# ---------------------------------------------------------------- PDF
def build_packing_pdf(delivery_note: str, doc_date: date, pallets: list, pallet_kg: float = PALLET_KG_DEFAULT,
                      po: str = "") -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import (BaseDocTemplate, Frame, NextPageTemplate, PageTemplate, Spacer, Table,
                                    TableStyle)

    for name, path in (("LS", FONT_REG), ("LS-B", FONT_BOLD)):
        if name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(name, str(path)))

    W, H = A4
    LM = 48
    CW = W - 2 * LM
    tot = compute_totals(pallets, pallet_kg)

    def first_page(c, _doc):
        c.setFillColor(colors.black)
        c.setFont("LS-B", 22)
        c.drawString(LM, H - 52, "PACKING LIST")
        c.setFont("LS-B", 14)
        c.drawString(LM, H - 74, "DELIVERY NOTE No")
        c.drawString(LM, H - 96, "DATE")
        c.setFont("LS", 13)
        c.drawCentredString(300, H - 50, COMPANY)
        c.setFont("LS", 11)
        c.drawCentredString(300, H - 74, delivery_note)
        c.drawCentredString(300, H - 96, f"{doc_date:%d/%m/%Y}")
        if LOGO.exists():
            lw = 132
            from reportlab.lib.utils import ImageReader
            iw, ih = ImageReader(str(LOGO)).getSize()
            c.drawImage(str(LOGO), W - LM - lw, H - 36 - lw * ih / iw, lw, lw * ih / iw, mask="auto")
        else:
            c.setFont("LS-B", 20)
            c.drawRightString(W - LM, H - 70, "LA DAIRY")

        def rule(y, w):
            c.setLineWidth(w)
            c.line(LM, y, W - LM, y)

        rule(H - 106, 1.6)
        rule(H - 111, 0.8)
        rows = [("Total Pallets", str(tot["pallets"])),
                ("Total Gross Weight (Kg)", _kg2(tot["gross"])),
                ("Total Net Weight (Kg)", _kg2(tot["net"]))]
        y = H - 132
        for k, (label, val) in enumerate(rows):
            c.setFont("LS-B", 14)
            c.drawString(LM, y, label)
            c.setFont("LS-B", 15)
            c.drawCentredString(300, y, val)
            if k == 0 and po.strip():
                c.setFont("LS-B", 14)
                c.drawString(W - LM - 95, y, po.strip())
            rule(y - 10, 1.6 if k == len(rows) - 1 else 0.8)
            y -= 27

    def later_page(c, _doc):
        c.setFont("LS", 9)
        c.drawString(LM, H - 30, f"PACKING LIST  {delivery_note}  {doc_date:%d/%m/%Y}")

    cols = [210, 52, 58, 52, 60, 67]
    cols = [w * CW / sum(cols) for w in cols]
    gray, grid = colors.Color(0.9, 0.9, 0.9), colors.black
    total_tbl = Table([["TOTAL", _num(tot["net"]), str(tot["cartons"]), str(tot["pallets"]), "", ""]],
                      colWidths=cols, rowHeights=[26])
    total_tbl.setStyle(TableStyle([
        ("FONT", (0, 0), (-1, -1), "LS-B", 11), ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("BACKGROUND", (0, 0), (-1, -1), gray),
        ("GRID", (0, 0), (-1, -1), 0.8, grid), ("LEFTPADDING", (0, 0), (0, 0), 4)]))

    data = [["DESCRIPTION OF PRODUCTS", "QTY", "Cartons", "Pallet", "LOT", "Expiry Date"]]
    for p in sorted(pallets, key=lambda x: x["no"]):
        for l in p["lots"]:
            data.append([l["product"], _num(l["kg"]), str(l["cartons"]), str(p["no"]), l["lot"],
                         f"{l['exp'].day}/{l['exp'].month}/{l['exp'].year}"])
    items = Table(data, colWidths=cols, rowHeights=[26] * len(data), repeatRows=1)
    items.setStyle(TableStyle([
        ("FONT", (0, 0), (-1, 0), "LS-B", 11), ("BACKGROUND", (0, 0), (-1, 0), gray),
        ("FONT", (0, 1), (-1, -1), "LS", 10.5), ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("GRID", (0, 0), (-1, -1), 0.8, grid),
        ("LEFTPADDING", (0, 0), (0, -1), 4)]))

    buf = BytesIO()
    doc = BaseDocTemplate(buf, pagesize=A4, leftMargin=LM, rightMargin=LM, topMargin=36, bottomMargin=36,
                          title=f"Packing List {delivery_note}")
    first_top = H - 222
    doc.addPageTemplates([
        PageTemplate(id="first", frames=[Frame(LM, 36, CW, first_top - 36, 0, 0, 0, 0)], onPage=first_page),
        PageTemplate(id="later", frames=[Frame(LM, 36, CW, H - 36 - 50, 0, 0, 0, 0)], onPage=later_page)])
    doc.build([total_tbl, Spacer(1, 14), NextPageTemplate("later"), items])
    return buf.getvalue()
