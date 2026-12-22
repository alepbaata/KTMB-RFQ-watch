"""Builds the office web page from rfq_log.csv. Usage: python site_build.py OUTPUT_FOLDER"""
import csv
import json
import re
import shutil
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

from rfq_excel import project_id, short_title

HERE = Path(__file__).parent


def load_rfqs(log=Path("rfq_log.csv"), excel_dir=Path("excel")):
    rfqs = {}
    if log.exists():
        with log.open(newline="", encoding="utf-8-sig") as fh:
            for line in csv.DictReader(fh):
                no = line["rfq"]
                r = rfqs.get(no)
                if r is None:
                    pid = project_id(no)
                    found = sorted(excel_dir.glob(f"RFQ-{pid}-*.xlsx")) if pid else []
                    r = rfqs[no] = {
                        "no": pid or no, "rfq": no,
                        "title": re.sub(r"^\s*SUPPLY (AND|&) DELIVERY( OF)?\s+", "", line["title"], flags=re.I),
                        "full": line["title"], "short": short_title({"title": line["title"]}), "review": line["category"] == "REVIEW",
                        "price": line["rfq_price_rm"], "buy": line["buy_by"],
                        "submit": line["submission_deadline"], "visit": line["site_visit"],
                        "pic": line["pic"], "phone": line["pic_phone"], "email": line["email"],
                        "delivery": line["delivery_line"] == "yes", "url": line["link"],
                        "excel": found[0].name if found else "", "items": [],
                    }
                if line["qty"] or line["item_no"]:
                    r["items"].append([line["item_no"], line["description"], line["qty"], line["uom"]])
    return list(rfqs.values())


def build(out):
    out = Path(out)
    (out / "excel").mkdir(parents=True, exist_ok=True)
    rfqs = load_rfqs()
    for r in rfqs:
        if r["excel"]:
            shutil.copy(Path("excel") / r["excel"], out / "excel" / r["excel"])
    now = datetime.now(timezone(timedelta(hours=8)))
    data = json.dumps({"updated": now.isoformat(timespec="minutes"), "rfqs": rfqs}).replace("<", "\\u003c")
    page = (HERE / "site_template.html").read_text(encoding="utf-8").replace("__DATA__", data)
    (out / "index.html").write_text(page, encoding="utf-8")
    print(f"Web page built with {len(rfqs)} RFQ(s).")


if __name__ == "__main__":
    build(sys.argv[1] if len(sys.argv) > 1 else "_site")
