"""
Detail-page scanner for KTMB RFQs.

For a matched RFQ it fetches the public detail page and extracts:
  title, RFQ price, buy-by / submission dates, site visit, briefing,
  person in charge (name, phone, email) and the item table
  (item no, description, quantity, UOM).

Lines that are delivery charges are flagged and left out of the item list,
because you asked for item price x quantity WITHOUT delivery.

It writes one markdown report per RFQ into reports/ and appends the items
to rfq_log.csv (open it in Excel).
"""
import csv
import re
import time
from pathlib import Path
from urllib.parse import quote_plus

import requests
from bs4 import BeautifulSoup

REPORT_DIR = Path("reports")
LOG_FILE = Path("rfq_log.csv")

LABELS = {
    "TITLE": "title",
    "RFQ PRICE (RM)": "rfq_price",
    "BRIEFING DATE": "briefing",
    "SITE VISIT DATE": "site_visit",
    "PURCHASE CLOSING DATE": "purchase_close",
    "SUBMISSION CLOSING DATE": "submission_close",
    "PERSON IN CHARGE": "pic",
    "PERSON IN CHARGE CONTACT NUMBER": "phone",
    "EMAIL ADDRESS": "email",
}
DELIVERY_RE = re.compile(r"deliver|penghantaran|\bcharges?\b|\bshipping\b|\bfreight\b", re.I)
QTY_RE = re.compile(r"^\d+([.,]\d+)?$")


def _clean(text):
    return re.sub(r"\s+", " ", text or "").strip()


def fetch_detail(url, verify=True, retries=3):
    last = None
    for attempt in range(retries):
        try:
            resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0 (rfq-watch)"},
                                timeout=30, verify=verify)
            resp.raise_for_status()
            return resp.text
        except requests.RequestException as exc:
            last = exc
            time.sleep(4 * (attempt + 1))
    raise RuntimeError(f"Could not fetch RFQ detail page: {last}")


def parse_detail(html):
    """Parse a detail page. Never raises on odd layouts; missing fields stay ''."""
    soup = BeautifulSoup(html, "html.parser")
    out = {v: "" for v in LABELS.values()}
    out["items"] = []
    out["delivery_lines"] = []
    out["closed"] = bool(re.search(r"will be closed today|RFQ is closed|has closed", soup.get_text(" "), re.I))

    for tr in soup.find_all("tr"):
        tds = tr.find_all("td")
        cells = [_clean(td.get_text(" ", strip=True)) for td in tds]

        # label -> value rows ("No | LABEL | value")
        for i, cell in enumerate(cells[:-1]):
            key = LABELS.get(cell.upper())
            if key and not out[key]:
                out[key] = cells[i + 1]
                break

        # item rows: No | Item number | Description | Quantity | UOM
        if len(cells) == 5 and re.fullmatch(r"\d+\.?", cells[0]) and QTY_RE.match(cells[3]):
            item = {
                "no": cells[0].rstrip("."),
                "item_no": cells[1],
                "description": cells[2],
                "qty": cells[3],
                "uom": cells[4],
            }
            if DELIVERY_RE.search(cells[2]) and not re.search(r"\bunit\b|\beach\b", cells[4], re.I):
                out["delivery_lines"].append(item)
            else:
                out["items"].append(item)
    return out


def search_link(item):
    q = f"{item['item_no']} {item['description']}"
    q = re.sub(r"\s+", " ", q)[:180]
    return "https://www.google.com/search?q=" + quote_plus(q)


def summary_text(d):
    """Compact text for the phone notification."""
    if not d:
        return ""
    if d.get("error"):
        return f"\n(Could not read details: {d['error'][:120]})"
    lines = []
    if d["pic"] or d["phone"] or d["email"]:
        lines.append(f"PIC: {d['pic'] or '-'} | {d['phone'] or '-'} | {d['email'] or '-'}")
    if d["site_visit"] and d["site_visit"] != "-":
        lines.append(f"Site visit: {d['site_visit']}")
    if d["items"]:
        for it in d["items"][:6]:
            lines.append(f"- {it['qty']} {it['uom']} x {it['description'][:150]}")
        if len(d["items"]) > 6:
            lines.append(f"- ... +{len(d['items']) - 6} more items (see reports/)")
    else:
        lines.append("Items: none found on the page. Open the link and check.")
    if d["delivery_lines"]:
        lines.append("Delivery charge is a separate line in this RFQ.")
    return "\n" + "\n".join(lines)


def write_report(row, d):
    REPORT_DIR.mkdir(exist_ok=True)
    safe = re.sub(r"[^A-Za-z0-9_.-]", "_", row["rfq"])
    md = [f"# {row['rfq']}: {row['title']}", ""]
    md += [
        f"- Category: {row['cat']}",
        f"- RFQ document price: RM{row['price']}",
        f"- Buy RFQ by: {row['last_purchase']}",
        f"- Submission deadline: {row['closing']}",
        f"- Link: {row['url']}",
    ]
    if d.get("error"):
        md += ["", f"Could not read the detail page: {d['error']}"]
    else:
        md += [
            f"- Site visit: {d['site_visit'] or '-'}",
            f"- Briefing: {d['briefing'] or '-'}",
            f"- Person in charge: {d['pic'] or '-'}",
            f"- PIC phone: {d['phone'] or '-'}",
            f"- Email: {d['email'] or '-'}",
            "",
            "## Items (delivery charge excluded)",
            "",
            "| # | Item no | Description | Qty | UOM | Est. unit price (RM) | Est. total (RM) | Price search |",
            "|---|---|---|---|---|---|---|---|",
        ]
        for it in d["items"]:
            md.append(f"| {it['no']} | {it['item_no']} | {it['description']} | {it['qty']} | {it['uom']} |  |  | [search]({search_link(it)}) |")
        if not d["items"]:
            md.append("| | | No items found on the page | | | | | |")
        if d["delivery_lines"]:
            md += ["", "Delivery charge line exists in this RFQ (not part of the item estimate): "
                   + "; ".join(f"{x['description']} {x['qty']} {x['uom']}" for x in d["delivery_lines"])]
        md += ["", "Estimated prices are left blank on purpose. Fill them in after checking suppliers."]
    (REPORT_DIR / f"{safe}.md").write_text("\n".join(md) + "\n", encoding="utf-8")


def _visit_text(d):
    """Site visit and/or briefing as one text for the log and the web page."""
    real = lambda v: v if v and re.search(r"\d", v) else ""
    briefing = real(d.get("briefing"))
    return "; ".join(x for x in (real(d.get("site_visit")), briefing and f"Briefing: {briefing}") if x) or "-"


def append_log(row, d):
    """Append one CSV line per item. Skips RFQs already logged."""
    header = ["rfq", "title", "category", "rfq_price_rm", "buy_by", "submission_deadline", "site_visit",
              "pic", "pic_phone", "email", "item_no", "description", "qty", "uom",
              "est_unit_price_rm", "est_total_rm", "delivery_line", "link"]
    exists = LOG_FILE.exists()
    if exists and f'"{row["rfq"]}"' in LOG_FILE.read_text(encoding="utf-8-sig"):
        return
    items = d.get("items") or [{"item_no": "", "description": "(no items read)", "qty": "", "uom": ""}]
    with LOG_FILE.open("a", newline="", encoding="utf-8-sig" if not exists else "utf-8") as fh:
        w = csv.writer(fh, quoting=csv.QUOTE_NONNUMERIC)
        if not exists:
            w.writerow(header)
        for it in items:
            w.writerow([
                row["rfq"], row["title"], row["cat"], row["price"], row["last_purchase"], row["closing"],
                _visit_text(d), d.get("pic", ""), d.get("phone", ""), d.get("email", ""),
                it["item_no"], it["description"], it["qty"], it["uom"], "", "",
                "yes" if d.get("delivery_lines") else "no", row["url"],
            ])
