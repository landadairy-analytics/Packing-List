"""
Σήμανση παλετών & Packing List — ΕΝΑ μόνο αρχείο.

Πώς το αλλάζεις:
  • Λίστα πελατών  → άλλαξε τη λίστα CUSTOMERS παρακάτω.
  • Λίστα προϊόντων → άλλαξε τη λίστα PRODUCTS παρακάτω.
  Κάθε όνομα μέσα σε εισαγωγικά, με κόμμα στο τέλος. Μετά πάτα «Commit» στο GitHub.
"""
import base64
import hashlib
import io
from io import BytesIO
import re
from datetime import date, datetime

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, Twips
from docx.table import Table as DocxTable
from docx.text.paragraph import Paragraph

# =====================================================================
#  ΡΥΘΜΙΣΕΙΣ ΠΟΥ ΑΛΛΑΖΕΙΣ ΕΣΥ
# =====================================================================
CUSTOMERS = [
    "AGORA GREEK DELICACIES LTD",
    "BIONATURAL",
    "Dairy Kompany Ltd",
    "DELICACY FOOD LIMITED",
    "FOOD POINT",
    "Food Republic Services Limited",
    "GYROS CITY WHOLESALERS",
    "KIRKEBY",
    "MA.GEO LTD",
    "MAGIC TASTE",
    "PAPAS FOODS UK LIMITED",
    "PATHOS CONTINENTAL FOODS LTD",
    "STAPLE FOOD",
    "THEOS BLOCK",
    "ZANFISH BLOCK",
    "ATHIENITIS SLICES",
    "ΓΡΗΓΟΡΙΟΥ Β.Ε. ΛΤΔ",
    "ZYMA",
    "ΓΑΛΑΚΤΟΚΟΜΙΚΑ ΠΡΟΙΟΝΤΑ Γ.Α.Χ",
]

PRODUCTS = [
    "GRILL CHEESE B-Grade",
    "GRILICIOUS B-Grade",
    "DELICATESSEN 200g",
    "GRILICIOUS 1 Kg",
    "GRILICIOUS 200g",
    "GRILICIOUS 225g",
    "GRILICIOUS 500g",
    "GRILICIOUS 900g",
    "GRILICIOUS BLOCK",
    "GRILICIOUS SLICES",
    "GRILL CHEESE 1 kg",
    "GRILL CHEESE 180g",
    "GRILL CHEESE 200g",
    "GRILL CHEESE 200g CHILI",
    "GRILL CHEESE 200g LACTOSE FREE",
    "GRILL CHEESE 225g",
    "GRILL CHEESE 250g",
    "GRILL CHEESE 500g",
    "GRILL CHEESE 900g",
    "GRILL CHEESE BLOCK",
    "GRILL CHEESE BLOCK 850-1150g",
    "GRILL CHEESE BURGER",
    "GRILL CHEESE SLICES",
    "GRILL CHEESE TRACKS",
    "ΤΥΡΙ ΦΛΑΟΥΝΑΣ",
    "GRILL CHEESE 300g",
    "GRILL CHEESE SLICES 0,6",
    "GRILL CHEESE 750g",
    "GRILL CHEESE SOUVLAKI 200g",
    "GRILICIOUS SOUVLAKI 200g",
    "GRILICIOUS 250g",
    "GRILICIOUS BLOCK 850-1150g",
    "GRILICIOUS SLICES 0,6",
]

COMPANY = "LA DAIRY M IKE"          # επωνυμία στην κορυφή του Packing List
PALLET_KG_DEFAULT = 25.0            # βάρος κάθε παλέτας (kg)



# =====================================================================
#  WORD ΣΗΜΑΝΣΗΣ
# =====================================================================
FONT = "Aptos"

# ---- Διάταξη όπως το πρότυπο της MA.GEO: κάθε LOT = ξεχωριστός πίνακας ----
BASE_FS = 12          # γράμματα πίνακα (pt) στο κανονικό μέγεθος
TITLE_PT = 36         # «PALLET No X» και επωνυμία
TOTAL_PT = 30         # «TOTAL NET WEIGHT»
COL_TW = [1523, 5093, 1522, 1957]                 # πλάτη στηλών (twips), άθροισμα 10095
ROW_MIN_TW = [501, 233, 199]                      # ελάχιστα ύψη: επικεφαλίδα / προϊόν / cartons
PAGE_USABLE_PT = 715                              # χρήσιμο ύψος A4 (με περιθώριο ασφαλείας για Word)
MIN_SCALE = 0.35                                  # κάτω από αυτό η παλέτα θα πιάσει 2 σελίδες
LH = 1.22                                         # λόγος ύψους γραμμής / μέγεθος γραμμάτων


def add_months(d: date, months: int) -> date:
    y, m = divmod(d.month - 1 + months, 12)
    y, m = d.year + y, m + 1
    try:
        return date(y, m, d.day)
    except ValueError:          # π.χ. 29/02 -> 28/02
        return date(y, m, 28)


def parse_date(text) -> date:
    """Δέχεται 13/11/2026, 13.11.2026, 13-11-2026, 13 11 2026, 13112026, 13/11/26.
    Πάντα ημέρα/μήνας/έτος. Πετάει ValueError αν δεν είναι έγκυρη ημερομηνία."""
    if isinstance(text, (date, datetime)):
        return text.date() if isinstance(text, datetime) else text
    t = str(text).strip()
    if re.fullmatch(r"\d{8}", t):
        t = f"{t[:2]}/{t[2:4]}/{t[4:]}"
    elif re.fullmatch(r"\d{6}", t):
        t = f"{t[:2]}/{t[2:4]}/{t[4:]}"
    t = re.sub(r"[.\-\s]+", "/", t)
    parts = t.split("/")
    if len(parts) != 3 or not all(p.isdigit() for p in parts):
        raise ValueError(t)
    d, m, y = (int(p) for p in parts)
    if y < 100:
        y += 2000
    return date(y, m, d)          # ValueError για π.χ. 31/02/2026


def lot_number(d: date) -> str:
    return d.strftime("%d%m%Y")


def fmt_num(x) -> str:
    return f"{x:g}" if isinstance(x, float) else str(x)


DATE_FMT = "%d.%m.%Y"   # μορφή ημερομηνίας μέσα στο Word


def _run(p, text, size, bold=True):
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)
    r.font.name = FONT
    r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    return r


def _mark_size(p, size):
    """Μέγεθος του «σημαδιού» παραγράφου: καθορίζει το ύψος μιας κενής παραγράφου."""
    pPr = p._p.get_or_add_pPr()
    rPr = OxmlElement("w:rPr")
    for tag in ("w:sz", "w:szCs"):
        e = OxmlElement(tag)
        e.set(qn("w:val"), str(int(round(size * 2))))
        rPr.append(e)
    pPr.append(rPr)


def _para(container, text="", size=12, bold=True, align=None, after=0):
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.0
    if align is not None:
        p.alignment = align
    _mark_size(p, size)
    if text:
        _run(p, text, size, bold)
    return p


def _cell(cell, lines, size, align=None):
    cell.paragraphs[0]._element.getparent().remove(cell.paragraphs[0]._element)
    for ln in lines or [""]:
        _para(cell, ln, size, True, align)


def _borders(table):
    tblPr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), "000000")
        b.append(e)
    tblPr.append(b)


def _widths(table, tw_list):
    table.autofit = False
    tblPr = table._tbl.tblPr
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    for col, w in zip(table.columns, tw_list):
        col.width = Twips(w)
    for row in table.rows:
        for c, w in zip(row.cells, tw_list):
            c.width = Twips(w)


def _wrap_lines(text: str, fs: float, width_pt: float) -> int:
    """Εκτίμηση πόσες γραμμές πιάνει ένα κείμενο σε κελί (συντηρητική)."""
    import math
    return max(1, math.ceil(len(str(text)) * fs * 0.62 / max(width_pt - 12, 1)))


def _estimate(lots: list, s: float, blanks: int) -> float:
    """Εκτιμώμενο ύψος σελίδας (pt) για κλίμακα s και αριθμό κενών γραμμών στην κορυφή."""
    ts, fs = TITLE_PT * s, BASE_FS * s
    h = (blanks + 3) * ts * LH                                   # κενές + PALLET + επωνυμία + κενή
    for lot in lots:
        h += 5 * s * LH + 12 * s                                 # διάστημα πριν από κάθε πίνακα
        texts = [lot["product"], "Production Date: 00.00.0000", "Expiry Date: 00.00.0000", "Lot. No. 00000000"]
        prod_lines = sum(_wrap_lines(t, fs, COL_TW[1] / 20) for t in texts)
        rows = (max(ROW_MIN_TW[0] / 20 * s, _wrap_lines("Nr. Crt", fs, COL_TW[0] / 20) * fs * LH),
                max(ROW_MIN_TW[1] / 20 * s, prod_lines * fs * LH),
                max(ROW_MIN_TW[2] / 20 * s, _wrap_lines("cartons", fs, COL_TW[2] / 20) * fs * LH))
        h += sum(rows) + 2
    h += (TOTAL_PT * s * LH + 12 * s) + TOTAL_PT * s * LH         # κενή + TOTAL
    return h


def layout_for(lots: list) -> dict:
    """Μεγαλύτερο μέγεθος (έως το κανονικό) που χωράει σε 1 σελίδα, με ξεχωριστό πίνακα ανά LOT."""
    s = 1.0
    while s >= MIN_SCALE - 1e-9:
        if _estimate(lots, s, 0) <= PAGE_USABLE_PT:
            blanks = 0
            while blanks < 3 and _estimate(lots, s, blanks + 1) <= PAGE_USABLE_PT:
                blanks += 1
            return {"scale": round(s, 3), "blanks": blanks, "fits": True, "font_pt": round(BASE_FS * s, 1)}
        s = round(s - 0.025, 3)
    return {"scale": MIN_SCALE, "blanks": 0, "fits": False, "font_pt": round(BASE_FS * MIN_SCALE, 1)}


def _layout(doc, pallet_no, customer, lots, total, lay):
    s, ts, fs = lay["scale"], TITLE_PT * lay["scale"], BASE_FS * lay["scale"]
    C = WD_ALIGN_PARAGRAPH.CENTER
    for _ in range(lay["blanks"]):
        _para(doc, "", ts, True, C)
    _para(doc, f"PALLET     Νο {pallet_no}", ts, True, C)
    _para(doc, customer, ts, True, C)
    _para(doc, "", ts, True, C)
    for lot in lots:
        _para(doc, "", 5 * s, True, None, after=12 * s)           # διάστημα πριν από κάθε πίνακα
        t = doc.add_table(rows=3, cols=4)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        _borders(t)
        for r, tw in zip(t.rows, ROW_MIN_TW):
            r.height = Twips(int(tw * s))
        for i, h in enumerate(["Nr. Crt", "Product", "U.M.", "BLOCK"]):
            _cell(t.rows[0].cells[i], [h], fs, C if i >= 2 else None)
        _cell(t.rows[1].cells[0], ["1."], fs)
        _cell(t.rows[1].cells[1], [
            lot["product"],
            f"Production Date: {lot['prod'].strftime(DATE_FMT)}",
            f"Expiry Date: {lot['exp'].strftime(DATE_FMT)}",
            f"Lot. No. {lot['lot']}",
        ], fs)
        _cell(t.rows[1].cells[2], ["kg"], fs, C)
        _cell(t.rows[1].cells[3], [fmt_num(lot["kg"])], fs, C)
        _cell(t.rows[2].cells[0], [""], fs)
        _cell(t.rows[2].cells[1], [""], fs)
        _cell(t.rows[2].cells[2], ["cartons"], fs, C)
        _cell(t.rows[2].cells[3], [str(lot["cartons"])], fs, C)
        _widths(t, COL_TW)
    _para(doc, "", TOTAL_PT * s, True, C, after=12 * s)
    _para(doc, f"TOTAL  NET WEIGHT : {fmt_num(total)} kg", TOTAL_PT * s, True, C)


def build_docx(customer: str, pallets: list, date_fmt: str = "%d.%m.%Y") -> bytes:
    """
    pallets: [ {"lots": [ {"product": str, "prod": date, "cartons": int, "kg": float,
                           "shelf_life_months": int (προαιρετικό, default 12)} ]} ]
    Επιστρέφει τα bytes του .docx. Κάθε LOT = ξεχωριστός πίνακας, κάθε παλέτα = 1 σελίδα.
    """
    global DATE_FMT
    DATE_FMT = date_fmt
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(1.27)
    doc.styles["Normal"].font.name = FONT

    for idx, pal in enumerate(pallets, start=1):
        lots = []
        for l in pal["lots"]:
            kg = float(l["kg"])
            lots.append({
                "product": l["product"], "prod": l["prod"],
                "exp": add_months(l["prod"], l.get("shelf_life_months", 12)),
                "lot": lot_number(l["prod"]), "cartons": l["cartons"],
                "kg": int(kg) if kg.is_integer() else round(kg, 2),
            })
        total = sum(l["kg"] for l in lots)
        n_before = len(doc.element.body) - 1      # χωρίς το sectPr
        _layout(doc, idx, customer, lots, total, layout_for(lots))
        if idx > 1:   # νέα σελίδα με το «PALLET Νο X», χωρίς κενή παράγραφο που μπορεί να γεμίσει σελίδα
            from docx.text.paragraph import Paragraph
            Paragraph(doc.element.body[n_before], doc).paragraph_format.page_break_before = True

    # αφαίρεση αρχικής κενής παραγράφου του προεπιλεγμένου εγγράφου
    body = doc.element.body
    first = body[0]
    if first.tag == qn("w:p") and not first.xpath(".//w:t"):
        body.remove(first)

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


# =====================================================================
#  PACKING LIST (ανάγνωση Word + PDF)
# =====================================================================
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
            tb = DocxTable(el, doc._body)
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

    for name, b64 in (("LS", FONT_REG_B64), ("LS-B", FONT_BOLD_B64)):
        if name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(name, io.BytesIO(base64.b64decode(b64))))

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
        from reportlab.lib.utils import ImageReader
        lw = 132
        logo = ImageReader(io.BytesIO(base64.b64decode(LOGO_B64)))
        iw, ih = logo.getSize()
        c.drawImage(logo, W - LM - lw, H - 36 - lw * ih / iw, lw, lw * ih / iw)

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


# =====================================================================
#  ΔΙΕΠΑΦΗ (Streamlit)
# =====================================================================
def today_athens() -> date:
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("Europe/Athens")).date()
    except Exception:
        return date.today()


def safe_name(name: str) -> str:
    """Αφαιρεί χαρακτήρες που δεν επιτρέπονται σε ονόματα αρχείων."""
    s = re.sub(r'[\\/:*?"<>|]+', " ", str(name))
    return re.sub(r"\s+", " ", s).strip(" .")


def fmt_kg(x: float) -> str:
    return f"{x:.2f}".rstrip("0").rstrip(".")


def labels_tab():
    customer = st.selectbox("Πελάτης", CUSTOMERS)
    st.markdown("Συμπλήρωσε **μία γραμμή ανά LOT**. Ο αριθμός παλέτας ομαδοποιεί τα LOT της ίδιας παλέτας. "
                "Μπορείς να κάνεις επικόλληση (copy/paste) απευθείας από Excel.")

    ver = st.session_state.get("table_ver", 0)
    empty = pd.DataFrame({
        "Παλέτα": pd.Series(dtype="float64"), "Προϊόν": pd.Series(dtype="object"),
        "Ημ. παραγωγής": pd.Series(dtype="object"), "Κιλά": pd.Series(dtype="float64"),
        "Κιβώτια": pd.Series(dtype="float64"),
    })
    edited = st.data_editor(
        empty, key=f"rows_{ver}", num_rows="dynamic", hide_index=True, use_container_width=True,
        column_config={
            "Παλέτα": st.column_config.NumberColumn(min_value=1, step=1, format="%d"),
            "Προϊόν": st.column_config.SelectboxColumn(options=PRODUCTS, required=True),
            "Ημ. παραγωγής": st.column_config.TextColumn(
                help="Πληκτρολόγησε ηη/μμ/εεεε, π.χ. 13/11/2026 (δέχεται και 13.11.2026 ή 13112026)", required=True),
            "Κιλά": st.column_config.NumberColumn(min_value=0.1),
            "Κιβώτια": st.column_config.NumberColumn(min_value=1, step=1, format="%d"),
        },
    )
    if st.button("🗑️ Νέα εργασία (καθαρισμός πίνακα)"):
        st.session_state.table_ver = ver + 1
        st.rerun()

    # ---- Κιλά ανά κιβώτιο (αυτόματα, μόνο για ανάγνωση) ----
    _kg = pd.to_numeric(edited["Κιλά"], errors="coerce")
    _ct = pd.to_numeric(edited["Κιβώτια"], errors="coerce")
    ratio = edited[["Παλέτα", "Προϊόν", "Ημ. παραγωγής", "Κιλά", "Κιβώτια"]].copy()
    ratio["Κιλά/κιβώτιο"] = (_kg / _ct.where(_ct > 0)).round(2)
    ratio = ratio.dropna(subset=["Κιλά/κιβώτιο"])
    if not ratio.empty:
        st.caption("Κιλά ανά κιβώτιο, για κάθε γραμμή που συμπλήρωσες (υπολογίζεται αυτόματα):")
        st.dataframe(ratio, hide_index=True, use_container_width=True, column_config={
            "Παλέτα": st.column_config.NumberColumn(format="%d"),
            "Κιβώτια": st.column_config.NumberColumn(format="%d"),
            "Κιλά/κιβώτιο": st.column_config.NumberColumn(format="%.2f"),
        })

    # ---- Έλεγχος ----
    df = edited.dropna(subset=["Παλέτα", "Προϊόν", "Ημ. παραγωγής", "Κιλά", "Κιβώτια"]).copy()
    df["Προϊόν"] = df["Προϊόν"].astype(str).str.strip()
    df = df[df["Προϊόν"] != ""]
    n_ignored = len(edited.dropna(how="all")) - len(df)
    if n_ignored > 0:
        st.info(f"{n_ignored} γραμμή/ές δεν είναι πλήρεις (λείπει κάποιο πεδίο) και δεν θα συμπεριληφθούν στο Word.")
    if df.empty:
        st.info("Πρόσθεσε τουλάχιστον μία γραμμή.")
        return

    parsed, bad = [], []
    for i, v in df["Ημ. παραγωγής"].items():
        try:
            parsed.append(parse_date(v))
        except ValueError:
            parsed.append(None)
            bad.append(f"γραμμή {list(edited.index).index(i) + 1}: «{v}»")
    if bad:
        st.error("Μη έγκυρη ημερομηνία (γράψε ηη/μμ/εεεε, π.χ. 13/11/2026) → " + " · ".join(bad))
        return
    df["Ημ. παραγωγής"] = parsed

    pallets, summary, warnings = [], [], []
    for no, g in df.sort_values("Παλέτα", kind="stable").groupby("Παλέτα", sort=True):
        merged = {}   # (προϊόν, ημερομηνία) -> LOT. Ίδια ημερομηνία στην ίδια παλέτα = ίδιο LOT, άρα αθροίζεται
        for _, r in g.iterrows():
            key = (r["Προϊόν"], r["Ημ. παραγωγής"])
            if key in merged:
                m = merged[key]
                warnings.append(
                    f"Παλέτα {int(no)}: η ημερομηνία {r['Ημ. παραγωγής']:%d/%m/%Y} ({r['Προϊόν']}) υπάρχει "
                    f"περισσότερες από μία φορές. Αθροίστηκαν: {m['kg']:g} + {float(r['Κιλά']):g} kg, "
                    f"{m['cartons']} + {int(r['Κιβώτια'])} κιβώτια.")
                m["kg"] += float(r["Κιλά"])
                m["cartons"] += int(r["Κιβώτια"])
                continue
            merged[key] = dict(product=r["Προϊόν"], prod=r["Ημ. παραγωγής"],
                               cartons=int(r["Κιβώτια"]), kg=float(r["Κιλά"]))   # λήξη = παραγωγή + 12 μήνες
        lots = list(merged.values())
        pallets.append(dict(lots=lots))
        lay = layout_for(lots)
        summary.append({"Παλέτα": str(int(no)), "LOT": len(lots), "Κιβώτια": sum(l["cartons"] for l in lots),
                        "Καθαρό βάρος (kg)": round(sum(l["kg"] for l in lots), 2),
                        "Γράμματα πίνακα": f"{lay['font_pt']:g} pt" + ("" if lay["fits"] else " (πάνω από 1 σελίδα)")})

    for w in warnings:
        st.warning("⚠️ " + w)

    tot_lots = sum(s["LOT"] for s in summary)
    tot_cartons = sum(s["Κιβώτια"] for s in summary)
    tot_kg = sum(s["Καθαρό βάρος (kg)"] for s in summary)
    st.subheader("Σύνοψη")
    st.dataframe(pd.DataFrame(summary + [{"Παλέτα": "ΣΥΝΟΛΟ", "LOT": tot_lots, "Κιβώτια": tot_cartons,
                                          "Καθαρό βάρος (kg)": round(tot_kg, 2), "Γράμματα πίνακα": ""}]),
                 hide_index=True, use_container_width=True)
    m1, m2, m3 = st.columns(3)
    m1.metric("Παλέτες", len(summary))
    m2.metric("Κιβώτια συνολικά", tot_cartons)
    m3.metric("Κιλά συνολικά", fmt_kg(tot_kg))

    st.download_button("⬇️ Κατέβασμα Word σήμανσης", build_docx(customer, pallets), type="primary",
                       file_name=f"{today_athens():%Y.%m.%d} {safe_name(customer)}.docx",
                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


def packing_tab():
    st.markdown("Ανέβασε το **Word της σήμανσης** που δημιούργησε η εφαρμογή και θα φτιαχτεί το Packing List σε PDF.")
    up = st.file_uploader("Αρχείο σήμανσης (.docx)", type=["docx"], key="pk_upload")
    if up is None:
        st.info("Επίλεξε ένα αρχείο σήμανσης για να ξεκινήσεις.")
        return
    raw = up.getvalue()
    digest = hashlib.md5(raw).hexdigest()[:10]
    try:
        parsed = parse_label_docx(io.BytesIO(raw))
    except Exception as e:
        st.error(f"Δεν μπόρεσα να διαβάσω το αρχείο: {e}")
        return
    pallets = parsed["pallets"]
    st.success(f"Πελάτης: **{parsed['customer'] or '—'}** · {len(pallets)} παλέτες · "
               f"{sum(len(p['lots']) for p in pallets)} LOT")

    c1, c2, c3 = st.columns(3)
    note = c1.text_input("Αριθμός δελτίου αποστολής", key="pk_note", placeholder="π.χ. Α-ΔΑΕ 125")
    date_text = c2.text_input("Ημερομηνία", value=f"{today_athens():%d/%m/%Y}", key="pk_date", help="ηη/μμ/εεεε")
    po = c3.text_input("Αρ. παραγγελίας (προαιρετικό)", key="pk_po", placeholder="π.χ. PO-15870")
    c4, c5 = st.columns(2)
    pallet_kg = c4.number_input("Βάρος κάθε παλέτας (kg)", min_value=0.0, value=PALLET_KG_DEFAULT,
                                step=1.0, key="pk_pallet_kg")
    box_default = c5.number_input("Προεπιλεγμένο βάρος κουτιού (γραμμάρια)", min_value=0.0, value=0.0, step=10.0,
                                  key="pk_box_default",
                                  help="Ισχύει για όσα LOT έχεις αφήσει κενό το βάρος κουτιού στον πίνακα.")

    base = pd.DataFrame([
        {"Παλέτα": p["no"], "Προϊόν": l["product"], "LOT": l["lot"], "Κιλά": l["kg"],
         "Κιβώτια": l["cartons"], "Βάρος κουτιού (g)": None}
        for p in pallets for l in p["lots"]])
    base["Βάρος κουτιού (g)"] = base["Βάρος κουτιού (g)"].astype("float64")
    st.markdown("**Βάρος κουτιού ανά LOT** (σε γραμμάρια, π.χ. 380). Κενό = προεπιλεγμένο βάρος.")
    edited = st.data_editor(
        base, key=f"pk_ed_{digest}", hide_index=True, use_container_width=True, num_rows="fixed",
        disabled=["Παλέτα", "Προϊόν", "LOT", "Κιλά", "Κιβώτια"],
        column_config={
            "Παλέτα": st.column_config.NumberColumn(format="%d"),
            "Κιβώτια": st.column_config.NumberColumn(format="%d"),
            "Βάρος κουτιού (g)": st.column_config.NumberColumn(min_value=0.0, step=10.0),
        })

    problems = []
    if not note.strip():
        problems.append("Συμπλήρωσε τον αριθμό δελτίου αποστολής.")
    try:
        doc_date = parse_date(date_text)
    except ValueError:
        doc_date = None
        problems.append("Μη έγκυρη ημερομηνία (γράψε ηη/μμ/εεεε).")
    boxes = edited["Βάρος κουτιού (g)"].fillna(box_default).astype(float).tolist()
    missing = [i + 1 for i, b in enumerate(boxes) if b <= 0]
    if missing:
        problems.append("Λείπει το βάρος κουτιού στις γραμμές: " + ", ".join(map(str, missing))
                        + " (συμπλήρωσέ το ή όρισε προεπιλεγμένο βάρος).")

    it = iter(boxes)
    filled = [{"no": p["no"], "lots": [{**l, "box_g": next(it)} for l in p["lots"]]} for p in pallets]
    t = compute_totals(filled, pallet_kg)
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Παλέτες", t["pallets"])
    m2.metric("Κιβώτια", t["cartons"])
    m3.metric("Καθαρό βάρος (kg)", fmt_kg(t["net"]))
    m4.metric("Μικτό βάρος (kg)", fmt_kg(t["gross"]))
    st.caption(f"Μικτό = καθαρό {t['net']:.2f} + κουτιά {t['boxes_kg']:.2f} + παλέτες {t['pallets_kg']:.2f} (kg)")

    for pr in problems:
        st.warning(pr)
    if problems:
        return
    pdf = build_packing_pdf(note.strip(), doc_date, filled, pallet_kg, po)
    st.download_button("⬇️ Κατέβασμα Packing List (PDF)", pdf, type="primary",
                       file_name=f"{doc_date:%Y.%m.%d} {safe_name(parsed['customer'] or 'Packing List')} Packing List.pdf",
                       mime="application/pdf")


def main():
    st.set_page_config(page_title="Σήμανση παλετών & Packing List", page_icon="📦", layout="wide")
    st.title("📦 Σήμανση παλετών & Packing List")
    tab_labels, tab_packing = st.tabs(["📦 Σήμανση παλετών", "📄 Packing List"])
    with tab_labels:
        labels_tab()
    with tab_packing:
        packing_tab()


# =====================================================================
#  ΕΜΒΑΠΤΙΣΜΕΝΑ ΔΕΔΟΜΕΝΑ (λογότυπο και γραμματοσειρές) — μην τα πειράξεις
# =====================================================================
LOGO_B64 = """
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
69dLpdZNC6XS6XQH/9k=
"""
FONT_REG_B64 = """
AAEAAAAOAIAAAwBgR0RFRgPvBCsAAGC4AAAAKEdQT1POLb4QAABg4AAAB6hHU1VCwfXF3wAAaIgAAABIT1MvMntb/NkAAAFoAAAA
YGNtYXCyOVuwAAAHLAAAAKxnYXNwABgACQAAYKgAAAAQZ2x5ZvpgbfgAAAqMAABVfGhlYWQVVL+eAAAA7AAAADZoaGVhDhIHMQAA
ASQAAAAkaG10ePY7dEEAAAHIAAAFZGxvY2GbmbInAAAH2AAAArRtYXhwAWYAmgAAAUgAAAAgbmFtZQfJF5AAAGAIAAAAfnBvc3T/
wACWAABgiAAAACAAAQAAAAIZmXOx0xpfDzz1AB8IAAAAAADIQPmaAAAAAOdRYhr+YP5OCC4HBgAAAAgAAgAAAAAAAAABAAAHPv5O
AEMIlf5g/vQILgABAAAAAAAAAAAAAAAAAAABWQABAAABWQBPAAUASQAEAAEAAAAAAAAAAAAAAAAAAwABAAMEowGQAAUAAAWaBTMA
AAEbBZoFMwAAA9EAZgISCAUCCwYEAgICAgIEgAAAgwAAAAoAAAAAAAAAADFBU0MAQAAgIRYF0/5RATMHPgGyAAAACQAAAAAEOgWB
AAAAIAAsBgAAzQI5AAACOQC5AtcAVwRzAAkEcwAWBx0ASQVWAEgBhwBoAqoAfwKqAAwDHQAhBKwAZAI5ALgCqgBbAjkAuwI5AAAE
cwBQBHMAnARzAGcEcwBOBHMALwRzAFIEcwBoBHMAaQRzAFkEcwBgAjkAuwI5ALgErABlBKwAZASsAGUEcwBUCB8AoQVWAAQFVgCo
BccAaAXHAKgFVgCoBOMAqAY5AGcFxwCoAjkAvQQAACAFVgCoBHMAqAaqAKgFxwCoBjkAYQVWAKgGOQBhBccAqAVWAF0E4wAuBccA
ngVWAAkHjQAJBVYALgVWAC0E4wBBAjkAkgI5AAACOQAQA8EACgRz/+ECqgBqBHMAVwRzAIQEAABXBHMAVgRzAFcCOQAdBHMAVgRz
AI4BxwCJAcf/zgQAAIoBxwCKBqoAiARzAIgEcwBWBHMAhARzAFYCqgCIBAAAOQI5AB8EcwCFBAAABwXH//0EAAAXBAAABQQAAFMC
rAAiAhQAtwKsACIErABcAjkAAAKqAPIEcwCHBHMAOgRzAHEEc//+AhQAtwRzAHMCqgAtBeUAHwL2ABoEcwBTBKwAZAKqAFsF5QAf
BGv/7wMzAHoEZABBAqoAKQKqABsCqgBIBJwAjARMAFACqgDzAqoAdwKqAFAC7AAbBHMAUwasADgGrAA4BqwASQTjAIMFVgAEBVYA
BAVWAAQFVgAEBVYABAVWAAQIAAAYBccAaAVWAKgFVgCoBVYAqAVWAKgCOQAJAjkAjgI5/9ICOQAHBccADgXHAKgGOQBhBjkAYQY5
AGEGOQBhBjkAYQSsAI4GOQBHBccAngXHAJ4FxwCeBccAngVWAC0FVgCoBOMAjgRzAFcEcwBXBHMAVwRzAFcEcwBXBHMAVwcdAEIE
AABXBHMAVwRzAFcEcwBXBHMAVwI5AAoCOQCHAjn/0wI5AAgEcwBWBHMAjARzAFYEcwBWBHMAVgRzAFYEcwBWBGQAQQTjACwEcwCL
BHMAiwRzAIsEcwCLBAAABQRzAIoEAAAFAjkAwgXHAFsCqgAAAqoAnAKqADMCqv/pAAD/ugKqAPkCqgB1AqoA8AQAAD4EAABXBAAA
PgI5ALgCqgDNAqoAHQVXAAQCOQC7Bkb/9Qa0//IDEv/oBjL/uwbYAEEGBf+7Acf/sAVWAAQFVgCoBGgAqAVYAD0FVgCoBOMAQQXH
AKgGOQBhAjkAvQVWAKgFWAAKBqoAqAXHAKgFMwBaBjkAYQXHAKgFVgCoBPIAbATjAC4FVgAtBmIAdQVWAC4GrwCRBfsAVwI5AAcF
VgAtBKAAVgORAEYEcwBqAccAiQRgAIUEoABWBJoAjgQAAAcEdABWA5EARgOHAFYEcwBqBHMAagHHAIkEAACKBAAADgScAIoEAAAA
A5UAVgRzAFYFhQBPBI0AhAPbAFYE8ABWAykAHQRgAIUFMABVBDMAFQW0AIcGPwBTAcf/zQRgAIUEcwBWBGAAhQY/AFMEmgBzBGAA
CQYuADkHqgAcBi4AOQR7AFAGPwBSBM8ARAY5AGEEcwBWBccAcgQAAFoE4wCoAzsAiAT/AAEEPAAyBg0ALgSdAGMHIACmBqoAhAVl
AGQEcwCOBWQApAQAAAoFVgBuBVYAbgTgAAcExQAWBeUAYQRuAEkDtgAUA0cAKATPAEQElQBiBAAAVwHH/84GOQBhA4kAUAOJAFAF
VgCoBHMAigXHAGgGqgCoBYAAjgSNAAoFxwBbBccAaAXHAFsGOQBhBHMAAAgAAAABxwB/AccAfwKqAEsCqgBLAs0AUQgAARYBVv5g
A3AAfARzABAIlQC8AjkAuwJaAGoCWgBIApgAAAKHAC0CoP/pAAAAAgAAAAMAAAAUAAMAAQAAABQABACYAAAAIgAgAAQAAgB+AP8D
dQN+A4oDjAOhA84D/yAUIBkgHSAiICYgrCEW//8AAAAgAKADdAN6A4QDjAOOA6MD0CATIBggHCAiICYgrCEW////4f/A/VP9T/1K
/Un9SP1H/UbhNOEx4S/hK+Eo4KXgPAABAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABUAFQApAD4AdwDLARsB
cgGAAZ8BvwHhAfkCDQIaAiUCMwJhAncCpQLhAwcDNgNvA4oD0QQMBB4ENwRLBF8EcgSpBSAFRgV9Ba8F2QXwBgYGPQZVBmEGgAac
BqsG3Ab4By0HUAeUB74IAwgWCDgITgh/CJ8ItgjNCN8I7gkACRUJIgkzCXsJswnfChYKRApmCq4K1grpCwYLIgsuC2oLlAu9C/YM
LQxNDI0MrQzYDPANGA04DWENdw2sDbkN7Q4TDhsOLw5vDqgO5g8QDyQPhA+WD/AQMxBbEGsQcxDPEN0RAxEiEU8RhhGXEcYR4hHq
EgkSHhJEEmoSehKKEpoS0BLcEugS9BMAEwwTGBNBE00TWRNlE3ETfROIE5MTnhOpE90T6RP1FAEUDRQZFCUURxSKFJYUohSuFLoU
xhTuFTYVQhVOFVoVZhVyFX4V2hXmFfIV/hYKFhYWIRYsFjcWQhaCFo4WmhamFrIWvhbKFuQXIBcsFzgXRBdQF1wXkRedF6kX2Rfu
F/oYIBhGGFwYbBh8GIUYsRi9GMkY0RjhGP0ZCRkVGSIZLxk8GUgZVRlhGWwZdBl8GYwZrhm2Gb4ZxhoDGgsaExoqGjIaOhpVGl0a
cBp4GpQanBqkGuMa6xsYG1MbXhuBG40bmRulG7AbvBv8HDocXhyXHNAdDB01HWkdfR2ZHcId8B4OHloeYh6THsYe/B8tH1MfeR+0
H98gCCBIIFMgXyBrIHcggyDOIRohQyFQIVwhlCHaIiEiWyKJIrUi9yMPIycjayOEI8Ej7CQsJG8kmyTHJPklQyWOJdEmEyZQJowm
wybtJw4nSieOJ5YnniemJ8kn7Sf1J/0oBSgiKEkohCiMKJgopCjfKOso9ykLKR8pQCliKXkpkCmdKcAqBSpGKlIqYipyKoYqmCq+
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
V19nWv4QAnsEpv78WAWB+1KgcgOc+n8CsrzLyb69yf56k4OFkZGGf/3mkpIAAQC7Ab4BfgKaAAMAABM1MxW7wwG+3NwAAQBqBfoC
EgbwAAUAAAElNTMXFQGg/srP2QX62R3iFAABAEgF+gHwBvAABQAAEzU3MxUFSNnP/soF+hTiHdkAAAEAAAX6ApYG/gAJAAABFSMn
IwcjNTczApZp2wLoaOrMBg4Ui4sU8AACAC0F+gJaBrIAAwAHAAABNTMVITUzFQG3o/3TpQX6uLi4uAAB/+kF+gK2BwYAFwAAASIu
AiMiBgcjPgIzMh4CMzI3MwYGAewqVE5HHzc2CVsLMFE/LFRORR5kEVwRZAX6JS0lPjlmaT0lLSV3lHgAAAAEADYAAwABBAkAAQAe
AAAAAwABBAkAAgAOAB4AAwABBAkABAAeAAAAAwABBAkABgAcACwATABpAGIAZQByAGEAdABpAG8AbgAgAFMAYQBuAHMAUgBlAGcA
dQBsAGEAcgBMAGkAYgBlAHIAYQB0AGkAbwBuAFMAYQBuAHMAAAADAAAAAAAA/70AlgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAwAI
AAIAEQAB//8AAwABAAAADAAAAAAAAAACAAQAAAC/AAEAxwFFAAEBRwFOAAEBUQFSAAEAAQAAAAoAOgBIAARERkxUABpjeXJsACRn
cmVrACRsYXRuACQABAAAAAD//wAAAAQAAAAA//8AAQAAAAFrZXJuAAgAAAABAAAAAQAEAAIACAABAAgAAQByAAQAAAA0AN4BCAEO
ATQBQgFgAXIBhAHOAgQCNgJ0An4ClgKMApYCoALGAswFXAMeA0wDbgOIA54D3AP2BAwEJgQwBLYFJAUyBVwFZgcuBbwGBgYMBkIG
eAcuBqIGyAbWBy4HAAcuBy4HLgdAB0YAAQA0AAEAEgAiACcALQAxADMANQA3ADgAOgBHAFMAVwBYAFoA0ADVANYA1wDZANsA3ADg
AOIA4wDnAOkA6gDrAOwA7QDvAPAA8gD7AP0A/wEBAQIBBQEGAQcBCAELAQ0BDgEQARMBFQFJAUoACgAi/48ANf/bADr/2wDQ/48A
2f+PANz/jwDj/48A6//bAOz/2wDy/9sAAQAS/2gACQAB/48ANf9oADf/aAA4/7QAOv9oAFf/2wBY/9sAWv/bAUr/aAADAA3/HQAP
/x0AIv+PAAcAAf+0ADX/aAA3/2gAOP9oADr/aABa/7QBSv+PAAQAAf/bAA3++AAP/vgAIv9oAAQANf/bADf/2wA4/9sAOv/bABIA
Af/bAA3/HQAO/48AD/8dABv/HQAc/x0AIv9oADD/2wBC/x0ARP8dAEb/HQBK/7QAUP8dAFP/tABU/x0AVv+0AFj/jwBa/48ADQAN
/0QADv+PAA//RAAb/7QAHP+0ACL/aABC/2gARv+PAEr/2wBQ/48AU/+0AFb/tABa/7QADAAN/48ADv/bAA//jwAb/9sAHP/bACL/
tABC/7QARv/bAFD/2wBT/9sAVv/bAFr/7gAPAAH/2wAN/vgADv9EAA/++AAb/48AHP97ACL/aABC/2gARv9EAEr/tABQ/0QAUf9o
AFL/RABW/48AV/+PAAIAR//bAUoAJQADAA3/jwAP/48BSgBMAAIADf+PAA//jwACAA3/aAAP/2gACQDg/9UA5//VAOv/aADs/2gA
7f/FAPL/aAD6/9sBBP/bAQ7/2wABAOz/vgAUANgAqgDZ/2gA3P9oAOD/jQDj/2gA5/+NAO3/jQDw/54A9f9oAPb/tAD4/0YA/v9o
AQD/tAEB/2gBA/9oAQb/RgEK/0YBDf9GAREAYgET/0YACwAB/48A4P/VAOf/1QDr/2gA7P9oAO3/xQDy/2gA+v/bAQT/2wEO/9sB
Sv9oAAgADf8fAA//HwDYAKQA2f9EANz/RADj/0QBAP+oAREAWAAGAAH/jwDg/9UA5//VAOv/iQDs/2gA8v9oAAUA2f/bANz/2wDj
/9sA7P++APL/vgAPAOD/wQDn/8EA7f+PAPP/5wD4/+cA+//nAP3/5wD//+cBBf/nAQb/5wEK/+cBDf/nARD/5wET/+cBFf/nAAYA
Af+PAOD/1QDn/9UA6/9oAOz/aADy/2gABQDZ/9sA3P/VAOP/2wDs/74A8v++AAYAAf/bAA3++gAP/voA2f9oANz/aADj/2gAAgEH
/54BC/+eACEAAf/bAA3/HwAP/x8AG/8fABz/HwDYALwA2f9oANz/aADg/9sA4/9oAOf/2wDt/9sA8P/bAPP/HwD0/x8A9/9OAPj/
HwD6/04A/P8fAP7/agEA/7QBA/9qAQT/jwEG/x8BCv8fAQz/UAEN/x8BDv+PAQ//agERALwBEv9OARP/HwEU/04AGwAB/9sADf76
AA7/RgAP/voAG/+PABz/jwDYALwA2f9oANz/aADg/40A4/9oAOf/jQDt/40A8P+eAPX/aAD2/7QA+P9GAPr/ngD+/2gBAP+0AQH/
aAED/2gBBv9GAQr/RgEN/0YBEQB5ARP/RgADANn/xQDs/74A8v++AAoA8/+yAPj/sgD7/7IA///ZAQb/sgEK/7IBDf+yARD/sgET
/7IBFf+yAAIA7P/RAPL/0QAVAAH/2wDYAKoA2f9oANz/aADg/40A4/9oAOf/jQDt/40A8P+eAPX/aAD2/7QA+P9GAP7/aAEA/7QB
Af9oAQP/aAEG/0YBCv9GAQ3/RgERAGIBE/9GABIA8/93APX/2wD4/3cA+v+qAPv/tAD+/9sA//+eAQD/2wEB/9sBBP+qAQb/dwEH
/6oBCv93AQv/qgEN/3cBEP93ARP/dwEV/3cAAQEC/9kADQDz/+cA+P/nAPv/5wD9/+cA///nAQX/5wEG/+cBCf/nAQr/5wEN/+cB
EP/nARP/5wEV/+cADQDz/+EA+P/hAPv/4QEF/+EBBv/hAQn/0QEK/+EBDP/PAQ3/2wEQ/+EBE//hART/zwEV/+EACgDz/8kA+P/J
APv/yQD9/8kBBf/JAQb/yQEJ/8kBCv/JAQ3/yQET/8kACQDz/+MA+P/jAP3/4wEG/+MBCf/jAQr/4wEN/+MBEP/jARX/4wADAQL/
2QEH/+MBC//jAAoA8//jAPj/4wD7/+MA/f/jAQb/4wEJ/+MBCv/jAQ3/4wEQ/+MBFf/jAAsA8//JAPj/yQD7/8kA/f/JAQb/yQEJ
/8kBCv/JAQ3/yQEQ/8kBE//JARX/yQAEAQL/2QEH/+MBC//jAQ7/yQABAUn/2wADAAH/tABU/9sBSv/bAAEAAAAKAEQARgAHREZM
VAAsYm9wbwA2Y29wdAA2Y3lybAA2Z3JlawA2aGVicgA2bGF0bgA2AAQAAAAA//8AAAAAAAAAAAAA
"""
FONT_BOLD_B64 = """
AAEAAAAOAIAAAwBgR0RFRgPyBC4AAGHcAAAAKEdQT1PQ56x1AABiBAAABzxHU1VCwfXF3wAAaUAAAABIT1MvMnyH/fYAAAFoAAAA
YGNtYXCyQFu3AAAHJAAAAKxnYXNwABEACwAAYcwAAAAQZ2x5ZuK5NGcAAAqEAABWemhlYWQV1i46AAAA7AAAADZoaGVhDooHFgAA
ASQAAAAkaG10eDdvZnoAAAHIAAAFXGxvY2HFX9tyAAAH0AAAArRtYXhwAWYAnwAAAUgAAAAgbmFtZQu3G7QAAGEAAAAAqnBvc3QA
AQDXAABhrAAAACAAAQAAAAIZmbrpQ2RfDzz1AB8IAAAAAADISWgmAAAAAOdRYhr+h/45CH8HKwABAAgAAgAAAAAAAAABAAAHPv5O
AEMI6/6H/ocIfwABAAAAAAAAAAAAAAAAAAABVQABAAABWQBQAAUATQAEAAEAAAAAAAAAAAAAAAAAAwABAAME4AK8AAUAAAWaBTMA
AAEbBZoFMwAAA9EAZgISCAUCCwcEAgICAgIEgAAAgwAAAAoAAAAAAAAAADFBU0MAIAAgIRYF0/5RATMHPgGyAAAACQAAAAAEOgWB
AAAAIAAsBgAAzQI5AAACqgDBA8sAhwRzACMEcwAbBx0AMwXHAFoB5wBtAqoAZgKqAAIDHQAGBKwAVgI5AIsCqgBQAjkAiwI5ABQE
cwBRBHMAgQRzAEcEcwAvBHMAHwRzAD8EcwBLBHMAWARzAEEEcwBHAqoAxQKqAMMErABWBKwAVQSsAFYE4wBeB80AdQXHADMFxwCJ
BccAVAXHAIkFVgCJBOMAiQY5AFQFxwCJAjkAiQRzAB8FxwCJBOMAiQaqAIkFxwCJBjkAVAVWAIkGOQBUBccAiQVWADsE4wAXBccA
ewVWAA4HjQACBVYAEgVWACME4wA9AqoAcwI5ABUCqgAZBKwALQRz/+wCqgBCBHMAPATjAIcEcwBQBOMAVARzAFACqgAjBOMAVATj
AI8COQCPAjn/4ARzAI8COQCPBx0AhwTjAIcE4wBQBOMAhwTjAFQDHQCHBHMASAKqABkE4wB/BHMACAY5//oEcwAOBHMAEAQAAFID
HQAhAj0AnAMdACsErABRAjkAAAKqAMIEcwAzBHMAFQRzADkEcwAIAj0AnARzADUCqgAQBeUAIAL2AC0EcwBcBKwAVAKqAFAF5QAg
BGv/7wMzAFoEZAAxAqoAMwKqACwCqgBXBJwAhgRzAEcCqgCNAqoAYAKqAFIC7AAtBHMAXQasAF4GrABeBqwAZwTjAHIFxwAzBccA
MwXHADMFxwAzBccAMwXHADMIAAAEBccAVAVWAIkFVgCJBVYAiQVWAIkCOf/YAjkAaAI5/6sCOf/XBccACAXHAIkGOQBUBjkAVAY5
AFQGOQBUBjkAVASsAFYGOQBUBccAewXHAHsFxwB7BccAewVWACMFVgCJBOMAjwRzADQEcwA0BHMANARzADQEcwA0BHMANAcdAEIE
cwBQBHMAUARzAFAEcwBQBHMAUAI5/8ACOQByAjn/rQI5/9gE4wBQBOMAhwTjAFAE4wBQBOMAUATjAFAE4wBQBGQAMQTjAAEE4wB/
BOMAfwTjAH8E4wB/BHMAEATjAI8EcwAQAjkAkQXHADgEcwA8Bf8AUAKqAAACqgAnAqr/8gAA/6MCqgDZAqoAWgKqAM8EcwA8BHMA
UARzADwCqgDDAqoAuQO4AG4FxwAkAqoAxQbTAC4HPwAkA8oAJAaZ/+YHawCABrT/0AI5/6kFxwAzBccAiQTPAIkFwABTBVYAiQTj
AD0FxwCJBjkAVAI5AIkFxwCJBVYADgaqAIkFxwCJBSYAVAY5AFQFxwCJBVYAiQTNAFoE4wAXBVYAIwaRAD8FVgASBnkAYAZqAFMC
Of/XBVYAIwTrAFADnABNBOMAawI5AIkEqAB/BOsAUATiAI4EcwAIBNoAVgPMAE0DrwBCBOMAawRTAFoCOQCJBHYAjwRzAAkE5QCQ
BHMAAAOQAEIE4wBQBiAAKgTzAHkEKQBPBXkAUAOSABIEqAB/BbkAUASbAA0GBwCBBsIAUQI5/9kEqAB/BOMAUASoAH8GwgBRBOIA
ZwSoABgGKQAjCAIAHwYpACMF/wBQBsIATgVpABQGOQBUBOMAUAXHAHwEcwBQBOMAiQOeAIgGAwAfBDwAHQZvABIE4gAfB+8Algcd
AGkFnwB9BOMAigWfAJEE1wAMBVYAVgVWAFYFJAAgBNQABAXhAFQEoABRBA4AEAOEACgFaQAUBPEAWgRzAFACOf/gBjkAVAPUAFAD
1ABRBVYAiQTjAI8FxwBUBqoAiQXrAI8E8wABBccAOAXHAFQFxwA4BjkAVARzAD4IAAAAAjkAiwI5AIsEAACXBAAAlwLNAEEIAADh
AVb+hwP1AH8EcwAKCOsAiQKqAFcAV//lAA//zwAAAAIAAAADAAAAFAADAAEAAAAUAAQAmAAAACIAIAAEAAIAfgD/A3UDfgOKA4wD
oQPOA/8gFCAZIB0gIiAmIKwhFv//AAAAIACgA3QDegOEA4wDjgOjA9AgEyAYIBwgIiAmIKwhFv///+H/wP1U/VD9S/1K/Un9SP1H
4TXhMuEw4SzhKeCm4D0AAQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAVABUAKwBBAHkA0QEhAXkBhwGmAcUB
5AH8AhICHwIsAjsCawKCAq4C7AMTA0MDfQObA+EEGwQxBE4EYgR2BIoEwQU5BV4FlwXGBewGAwYZBkwGZQZyBpIGrwa+BusHCAc5
B18HnwfJCA4IIQhECF8IjwiwCMkI4AjzCQIJFQkrCTcJSQmUCcsJ9wotCl0KfwrDCukK/gseCzsLSAuDC6sL2AwPDEMMZwykDMYM
7A0GDTENUA16DZANxQ3TDgcOLA40DkoOiw7EDwIPLA9CD58PsRAOEEwQcxCDEIsQ5hD0ERwROxFlEZwRrRHaEfYSBBImEjsSYRKH
EpcSpxK3Eu0S+RMFExETHRMpEzUTXhNqE3YTghOOE5oTpROwE7sTxhP2FAIUDhQaFCYUMhQ+FGAUoxSvFLsUxxTTFN8VCBVPFVsV
ZxVzFX8VixWXFfIV/hYKFhYWIhYuFjoWRRZQFlsWnRapFrUWwRbNFtkW5Rb/Fz0XSRdVF2EXbRd5F6wXuBfFF/UYIhhiGHcYnRjF
GN0Y7Rj9GQYZDhlCGXcZfxmQGawZuBnAGc0Z2hnnGfMZ/xoLGhcaHxonGjgaWhpiGmoachqqGrIauhrVGt0a5RsAGwgbGxsjGz8b
RxtPG5EbmRvKHAUcEBwcHCgcNBxAHEscVxyVHNQc9x0tHWgdoh3LHfgeDR4qHlMegR6hHuke8R8jH1Qfjh+/H+cgDiBKIIMgryDu
IPkhBSERIR0hKSF6Icch7SH6IgYiDiJOIpwi0yMDIywjbiOHI58j5CP9JDgkZySnJOYlEiVAJW8luyYCJkMmhCa+JvonLidiJ4Un
xygKKBIoGigiKEkobyh3KH8ohyilKMspAykLKRcpIylaKWcpcymJKZ4pwynnKf4qGSomKkkqiyrNKt4q7isDKxUrPQACAM0AAAUy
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
MhcWFjMyNxUGBgNUS5FLh1ZHd0FxnmmJhGQthnJAdQIEKhovKy3VVC8uGFzbLCQA//8AAAAAAAAAABAGAAEAAAACAML+uQHoBDoA
AwAHAAATESERARMzE8gBIP7aIOYgAywBDv7y+40D1fwrAAIAM//fBEQFgQAdACYAACUmAjU0Ejc1MxUVFhYXBSYnJicRNjc2NwUG
BgcVBxMGBwYVFBcWFwH51vDr3KKp2hz+5g84GyMmHjwNARsW4LKjAUMpQEIqQJ4VARDr6AEaGbgCthO7lw5aMhgN/VoNHDZlDJnL
Fb8CBCoVPFykrls5FQABABUAAAReBZYAJgAAAQYGIyE1NjY1NSM1MzU0NjMyFhcHJiYjIgYVFSEVIRUUBgchMjY3BF4f0pf9SmZL
vLLW1KnCLOkVUkJbUAEe/uJSZAF8aGsRAWusv806kGlcqvjJz4qZL01Gc33hqlpnkjhjXgACADkAqgQ5BKwAGwAnAAATNDcnNxc2
MzIXNxcHFhUUBxcHJwYjIicHJzcmNxQWMzI2NTQmIyIGhjyFnYNld3lih56IPDqGnoVkeXpih52HOuJ6V1V7elZWewKseGWFnIU7
O4eeh2N4dmOFoIc7OYmeiWN6Vnt8VVZ7egAAAQAIAAAEagWBABYAAAEhFSEVIRUhFSE1ITUhNyE1IQEhAQEhAv4BFP6uAVL+rv7w
/rABUAL+rgEU/pQBIQEOARIBIQKzkqKT7OyTopICzv2sAlQAAgCc/jkBogWuAAMABwAAExEhEQERIRGcAQb++gEGAqQDCvz2+5UD
C/z1AAACADX/GwQgBZMAMwA+AAABMhYXByYmIyIGFRQWFhceAhUUBgcWFRQGIyImJzcWFjMyNjU0JiYnJiY1NDY3JiY1NDYBNCYn
BhUUFhYXNgI/wusb7w1yWnBpNmODqKFVble1++nf8SftFHt7en4wZ7nOq25nWmLrAdN3rcE2ZIjDBZONhRk+QztBKTkrHSZSeldd
jxtPsaexi5UlUEtBUDA8LSwxnHBdgCMmiFSVpPzFR0whF4IpNyofCgACABAErwKbBYoAAwAHAAABNTMVITUzFQHC2f111gSv29vb
2wADACD/8AXGBZYADwAfADkAAAEUAgQjIiQCNTQSJDMyBBIHNAIkIyIEAhUUEgQzMiQSJRQWMzI2NxcGBiMiJjU0NjMyFhcHJiYj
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
AXgBvgH0AioCaAJuAoYCfAKGApAExgTQBMYCtgLgA0ADVgMCA0ADVgNsA4IDjAQSBIQElgSgBMYE0Aa4BSoFdAWqBewGuAYWBkQG
TgZ4BooGxga4BsYG1AbaAAEANAABABIAIgAnAC0AMQAzADUANwA4ADoARwBTAFcAWABaANEA1gDXANgA2gDcAN0A4QDjAOQA6ADq
AOsA7ADtAO4A7wDwAPEA8wD8AP4BAgEDAQYBBwEIAQkBDAEOAQ8BEQEUARYBSgFLAAgAIv+0ADr/2wDR/7QA2v+0AN3/tADk/7QA
7f/bAPP/2wABABL/jwAJAAH/tAA1/2gAN/9oADj/jwA6/0QAV/+0AFj/2wBa/7QBS/+PAAMADf8dAA//HQAi/48ABwAB/9sANf9o
ADf/aAA4/48AOv9EAFr/tAFL/48ABAAB/9sADf74AA/++AAi/2gAAwA3/9sAOP/bADr/tAARAA3/HQAO/48AD/8dABv/HQAc/x0A
Iv9oADD/2wBC/2gARP9oAEb/aABK/9sAUP9oAFP/jwBU/2gAVv9oAFj/aABa/2gADQAN/0QADv+PAA//RAAb/48AHP+PACL/aABC
/48ARv+PAEr/2wBQ/2gAU/+PAFb/tABa/7QADQAN/48ADv/XAA//jwAb/9sAHP/bACL/jwBC/7QARv/bAEr/7gBQ/9sAU//bAFb/
2wBa/9sADwAB/9sADf8dAA7/jwAP/x0AG/9oABz/aAAi/0QAQv+PAEb/jwBK/7QAUP9oAFH/jwBS/2gAVv+PAFf/jwABAUsAJQAD
AA3/jwAP/48BSwBMAAIADf+0AA//tAACAA3/aAAP/2gACQDh/8kA6P/JAOz/VgDt/0YA7v/JAPP/RgD7/7QBBf+0AQ//tAAKAOH/
yQDo/8kA7P9WAO3/RgDu/8kA8/9GAPv/tAEF/7QBD/+0AUv/jwAIAA3/HwAP/x8A2v8hAN3/IQDk/yEA9/++AQH/vgESAF4ADwDh
/6IA6P+iAO7/ogD0/9EA+f/RAPz/0QD+/9EBAP/RAQb/0QEH/9EBC//RAQ7/0QER/9EBFP/RARb/0QAFAOH/yQDo/8kA7P9WAO3/
RgDz/0YABQDa/8kA3f/JAOT/yQDt/8cA8//HAAUADf76AA/++gDa/2gA3f9oAOT/aAACAQj/3QEM/90AIQAN/x8ADv+PAA//HwAb
/x8AHP8fANkA8gDa/2gA3f9cAOH/2wDk/2gA6P/bAO7/yQDx/9sA9P9oAPX/aAD5/2gA+/9oAPz/rAD9/2gA//9oAQH/2wEE/2gB
Bf9oAQf/aAEL/2gBDf9oAQ7/aAEP/4UBEP9oARIAXAET/2gBFP9oARX/aAAcAA3/HwAO/48AD/8fABv/aAAc/2gA2QEAANr/RgDd
/0YA4f+yAOT/RgDo/7IA7v+yAPH/sgD0/2gA9v+0APf/tAD5/2gA+/+sAPz/tAD//7QBAf+0AQL/tAEE/7QBB/9oAQv/aAEO/2gB
EgBcART/aAAEANr/yQDs/8kA7f/HAPP/xwACARH/5QEW/+UACQD0/9sA+f/bAPz/2wEH/9sBC//bAQ7/2wER/9sBFP/bARb/2wAC
AO3/xwDz/8cAFgDZAQAA2v9GAN3/RgDh/7IA5P9GAOj/sgDu/7IA8f+yAPT/aAD2/7QA9/+0APn/aAD8/7QA//+0AQH/tAEC/7QB
BP+0AQf/aAEL/2gBDv9oARIAXAEU/2gAEgD0/40A9v/PAPn/jQD7/74A/P+0AP//zwEA/7QBAf/PAQL/zwEF/74BB/+NAQj/tAEL
/40BDP+0AQ7/jQER/40BFP+NARb/jQANAPT/vAD5/7wA/P+8AP7/vAEA/+MBBv+8AQf/vAEK/7wBC/+8AQ7/vAER/7wBFP+8ARb/
vAAQAPT/5wD4/+EA+f/nAPz/5wD+/+cBBv/nAQf/5wEK/+cBC//nAQ3/4QEO/+cBEf/nARP/4QEU/+cBFf/hARb/5wAKAPT/5wD5
/+cA/P/nAP7/5wEG/+cBB//nAQr/5wEL/+cBDv/nART/5wALAPT/xwD5/8cA/P/HAP7/xwED/7QBB//HAQr/xwEL/8cBDv/HARH/
xwEW/8cAAgEI/8cBDP/HAAoA9P/HAPn/xwD8/8cA/v/HAQf/xwEK/8cBC//HAQ7/xwER/8cBFv/HAAQBA//nAQj/xwEM/8cBD/+2
AAsA9P+2APn/tgD8/7YA/v+2AQf/tgEK/7YBC/+2AQ7/tgER/9UBFP+2ARb/1QADAQj/xwEM/8cBD/+2AAMBCP/HAQz/xwEP/9UA
AQFK/7QAAwAB/48AVP+0AUv/tAABAAAACgBEAEYAB0RGTFQALGJvcG8ANmNvcHQANmN5cmwANmdyZWsANmhlYnIANmxhdG4ANgAE
AAAAAP//AAAAAAAAAAAAAA==
"""


main()
