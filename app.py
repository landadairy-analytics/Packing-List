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
    "AEGEAN FOODS",
    "ATHIENITIS SLICES",
    "BIONATURAL",
    "ΓΑΛΑΚΤΟΚΟΜΙΚΑ ΠΡΟΙΟΝΤΑ Γ.Α.Χ",
    "ΓΡΗΓΟΡΙΟΥ Β.Ε. ΛΤΔ",
    "Dairy Kompany Ltd",
    "DELICACY FOOD LIMITED",
    "FOOD POINT",
    "Food Republic Services Limited",
    "GYROS CITY WHOLESALERS",
    "ΚΑΝΤΙΛΑΦΤΗΣ",
    "KIRKEBY",
    "MA.GEO LTD",
    "MAGIC TASTE",
    "PAPAS FOODS UK LIMITED",
    "PATHOS CONTINENTAL FOODS LTD",
    "STAPLE FOOD",
    "THEOS BLOCK",
    "ZANFISH BLOCK",
    "ZYMA",  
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

# Στο Packing List, μετά τα 8 ψηφία του LOT μπαίνει ένα ψηφίο ανάλογα με το προϊόν.
# (αν το όνομα του προϊόντος περιέχει τη λέξη αριστερά, μπαίνει το ψηφίο δεξιά)
LOT_SUFFIX_RULES = [("GRILICIOUS", "4"), ("GRILL CHEESE", "2"), ("DELICATESSEN", "2"), ("ΤΥΡΙ ΦΛΑΟΥΝΑΣ", "2")]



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
    pallets: [ {"no": αριθμός παλέτας (προαιρετικό, αλλιώς 1,2,3...), "lots": [ {"product": str, "prod": date, "cartons": int, "kg": float,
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
        _layout(doc, pal.get("no", idx), customer, lots, total, layout_for(lots))   # αριθμός παλέτας όπως τον έγραψε ο χρήστης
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
def lot_suffix(product: str):
    p = str(product).upper()
    for key, sfx in LOT_SUFFIX_RULES:
        if key in p:
            return sfx
    return None


def packing_lot(product: str, lot: str) -> str:
    """LOT όπως γράφεται στο Packing List: 8 ψηφία, κενό και ψηφίο προϊόντος, π.χ. «07122026 2»."""
    sfx = lot_suffix(product)
    return f"{lot} {sfx}" if sfx and len(lot) == 8 and lot.isdigit() else lot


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
    """Ακέραια κιλά (στρογγυλοποίηση στο πλησιέστερο) σε μορφή 3.014,00"""
    return f"{int(x + 0.5):,}".replace(",", ".") + ",00"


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
        logo = ImageReader(io.BytesIO(base64.b64decode(LOGO_B64)))
        iw, ih = logo.getSize()
        lw = min(132, 66 * iw / ih)          # χωράει σε πλαίσιο 132 x 66 pt
        lh = lw * ih / iw
        c.drawImage(logo, W - LM - lw, H - 34 - lh, lw, lh, mask="auto")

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

    cols = [205, 46, 54, 46, 76, 72]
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
            data.append([l["product"], _num(l["kg"]), str(l["cartons"]), str(p["no"]), packing_lot(l["product"], l["lot"]),
                         f"{l['exp'].day}/{l['exp'].month}/{l['exp'].year}"])
    items = Table(data, colWidths=cols, rowHeights=[26] * len(data), repeatRows=1)
    items.setStyle(TableStyle([
        ("FONT", (0, 0), (-1, 0), "LS-B", 11), ("BACKGROUND", (0, 0), (-1, 0), gray),
        ("FONT", (0, 1), (-1, -1), "LS", 10.5), ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("GRID", (0, 0), (-1, -1), 0.8, grid),
        ("LEFTPADDING", (0, 0), (0, -1), 4),
        ("LEFTPADDING", (1, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3)]))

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
        pallets.append(dict(no=int(no), lots=lots))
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
        {"Παλέτα": p["no"], "Προϊόν": l["product"], "LOT": packing_lot(l["product"], l["lot"]), "Κιλά": l["kg"],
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
    m3.metric("Καθαρό βάρος (kg)", _kg2(t["net"]))
    m4.metric("Μικτό βάρος (kg)", _kg2(t["gross"]))
    st.caption(f"Μικτό = καθαρό {t['net']:.2f} + κουτιά {t['boxes_kg']:.2f} + παλέτες {t['pallets_kg']:.2f} (kg)")

    no_rule = sorted({l["product"] for p in pallets for l in p["lots"] if lot_suffix(l["product"]) is None})
    if no_rule:
        st.warning("Δεν υπάρχει κανόνας για το ψηφίο του LOT στα προϊόντα: " + ", ".join(no_rule)
                   + ". Το LOT τους γράφεται με τα 8 ψηφία μόνο.")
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
