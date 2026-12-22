"""
Fills the ARFT RFQ Excel template (RFQ-CXXXXXX_Project_name.xlsx) from a scanned RFQ.

RFQ Details sheet : client, RFQ no, title, PIC, phone, link, date, no. of unique parts, deadline.
RFQ List sheet    : one row per item (part number, description, qty, UOM). The template has a
                    single item row, so for N items the rows below it (totals, notes) are pushed
                    down and every formula, the input validation and the print area follow.

Left blank on purpose: Project ID, all prices, suppliers, incoterms, warranty, validity.
The RFQ's delivery-charge line is NOT put in the parts list; it is noted under "Delivery term".
"""
import math
import re
from copy import copy
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.worksheet.cell_range import MultiCellRange

TEMPLATE = Path(__file__).with_name("RFQ-CXXXXXX_Project_name.xlsx")
OUT_DIR = Path("excel")
CLIENT_NAME = "Keretapi Tanah Melayu Berhad (KTMB)"
MAX_TITLE = 40  # characters of RFQ title kept in the file name
TRAILING_FILLER = {"FOR", "OF", "AND", "AT", "IN", "TO", "ON", "WITH", "DI", "DAN", "UNTUK", "KE", "BAGI", "SERTA", "&"}


def _date(text):
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", text or "")
    if not m:
        return None
    try:
        return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


def _num(text):
    try:
        v = float(str(text).replace(",", ""))
        return int(v) if v.is_integer() else v
    except ValueError:
        return text


def project_id(rfq_no):
    """KTM30003697 -> K3-03697 (K + first digit, dash, last 5 digits). Revision suffixes (-2, ,1) are ignored."""
    m = re.match(r"^\s*KTM(\d{8})", rfq_no or "", re.I)
    return f"K{m.group(1)[0]}-{m.group(1)[-5:]}" if m else None


def short_title(row):
    """RFQ title without 'SUPPLY AND DELIVERY OF', cut to MAX_TITLE characters."""
    title = re.sub(r"^\s*(SUPPLY\s+AND\s+DELIVERY|SUPPLY|DELIVERY)(\s+OF)?\s*", "", row["title"], flags=re.I)
    title = re.sub(r"\b0?\d+\s+LINE\s+ITEMS?\b", "", title, flags=re.I)
    title = re.sub(r"[^A-Za-z0-9 ]", " ", title)
    title = re.sub(r"\s+", " ", title).strip()
    if len(title) > MAX_TITLE:  # cut at a word boundary
        title = title[:MAX_TITLE].rsplit(" ", 1)[0]
    words = title.split()
    while len(words) > 1 and words[-1].upper() in TRAILING_FILLER:  # no dangling "FOR", "OF", "AND"...
        words.pop()
    title = " ".join(words)
    return title


def _file_name(row, today):
    """RFQ-<project id>-<short title>.xlsx, e.g. KTM30003697 -> RFQ-K3-03697-AIR CYLINDER FOR EMU CLASS 83.xlsx"""
    return f"RFQ-{project_id(row['rfq']) or re.sub(r'[^A-Za-z0-9]+', '', row['rfq'])}-{short_title(row) or row['rfq']}"


def _free_path(out_dir, stem, rfq_no):
    """Same RFQ re-run -> overwrite. Different RFQ with the same name -> add -2, -3."""
    path, k = out_dir / f"{stem}.xlsx", 1
    while path.exists():
        try:
            same = openpyxl.load_workbook(path, read_only=True)["RFQ Details"]["C5"].value == rfq_no
        except Exception:
            same = False
        if same:
            break
        k += 1
        path = out_dir / f"{stem}-{k}.xlsx"
    return path


def _quote_formulas(lst, r):
    """Quantities follow column D into the selling + 3 supplier blocks; RM cost from USD x rate (cell Q6);
    totals for all three suppliers. Blank inputs stay blank."""
    for col in ("K", "T", "AD", "AN"):                       # quantity required
        lst[f"{col}{r}"] = f"=D{r}"
    for usd, rm, qty, total in (("R", "S", "T", "U"), ("AB", "AC", "AD", "AE"), ("AL", "AM", "AN", "AO")):
        lst[f"{rm}{r}"] = f'=IF({usd}{r}="","",{usd}{r}*$Q$6)'   # type over it if the quote is in RM
        lst[f"{total}{r}"] = f'=IF({rm}{r}="","",{rm}{r}*{qty}{r})'
        for c in (usd, rm, total):
            if lst[f"{c}{r}"].number_format == "General":
                lst[f"{c}{r}"].number_format = "#,##0.00"


def fill_template(row, detail, today, out_dir=OUT_DIR, template=TEMPLATE):
    """Build one filled workbook. Returns the path written."""
    detail = detail or {}
    items = detail.get("items") or []
    n = max(1, len(items))
    extra = n - 1

    wb = openpyxl.load_workbook(template)
    det, lst = wb["RFQ Details"], wb["RFQ List"]

    # ---------------------------- RFQ Details sheet ----------------------------
    values = {
        "C4": CLIENT_NAME,
        "C5": row["rfq"],
        "C6": (detail.get("title") or row["title"]).strip(" ."),
        "C7": detail.get("pic", ""),
        "C8": detail.get("phone", ""),
        "C9": row["url"],
        "C13": project_id(row["rfq"]),
        "C15": len(items) if items else None,
    }
    for cell, val in values.items():
        det[cell] = val or None
        if cell in ("C4", "C5", "C6", "C7", "C8", "C9", "C13"):
            det[cell].font = copy(det["B4"].font)
            det[cell].alignment = copy(det["B4"].alignment)
    det["C9"].hyperlink = row["url"]

    det["C14"] = today
    det["C14"].number_format = "dd/mm/yyyy"
    deadline = _date(detail.get("submission_close")) or _date(row.get("closing"))
    det["C17"] = deadline
    det["C17"].number_format = "dd/mm/yyyy"

    # ----------------------------- RFQ List sheet ------------------------------
    max_row, max_col = lst.max_row, lst.max_column
    if extra:
        lst.move_range(f"A11:{openpyxl.utils.get_column_letter(max_col)}{max_row}", rows=extra, translate=False)
        for r in range(max_row, 10, -1):  # row heights follow their rows
            lst.row_dimensions[r + extra].height = lst.row_dimensions[r].height
        for r in range(11, 11 + extra):
            lst.row_dimensions[r].height = lst.row_dimensions[10].height
            for c in range(1, max_col + 1):
                src, dst = lst.cell(10, c), lst.cell(r, c)
                dst._style = copy(src._style)
                if isinstance(src.value, str) and src.value.startswith("="):
                    dst.value = Translator(src.value, origin=src.coordinate).translate_formula(dst.coordinate)

    last_item = 9 + n
    totals = 10 + n
    for c in range(1, max_col + 1):  # fix SUM ranges in the totals row
        cell = lst.cell(totals, c)
        if isinstance(cell.value, str) and cell.value.startswith("=SUM("):
            cell.value = re.sub(r"\(([A-Z]+)10:([A-Z]+)10\)", rf"(\g<1>10:\g<2>{last_item})", cell.value)

    for i in range(n):
        r = 10 + i
        it = items[i] if i < len(items) else None
        lst.cell(r, 1).value = i + 1
        _quote_formulas(lst, r)
        if it:
            lst.cell(r, 2).value = it["item_no"] if it["item_no"] != "-" else None
            lst.cell(r, 3).value = it["description"]
            lst.cell(r, 4).value = _num(it["qty"])
            lst.cell(r, 5).value = it["uom"].lower()
            lines = max(1, math.ceil(len(it["description"]) / 36))
            lst.row_dimensions[r].height = max(14.4, 13.2 * lines + 2)

    for dv in lst.data_validations.dataValidation:  # keep the >=1 check on every item row
        refs = str(dv.sqref).split()
        dv.sqref = MultiCellRange(" ".join(re.sub(r"([A-Z]+)10$", rf"\g<1>10:\g<1>{last_item}", x) for x in refs))
    if lst.print_area:
        lst.print_area = f"A5:D{11 + n}"

    dl = detail.get("delivery_lines") or []
    if dl:
        for r in range(totals + 1, lst.max_row + 1):
            v = lst.cell(r, 2).value
            if isinstance(v, str) and v.strip().lower().startswith("delivery term"):
                lst.cell(r, 2).value = (v.rstrip() + " RFQ has a separate delivery charge line ("
                                        + "; ".join(f"{x['qty']} {x['uom']}" for x in dl) + "), not included above.")
                break

    out_dir = Path(out_dir)
    out_dir.mkdir(exist_ok=True)
    path = _free_path(out_dir, _file_name(row, today), row["rfq"])
    wb.save(path)
    return path
