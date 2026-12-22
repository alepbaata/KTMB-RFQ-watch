#!/usr/bin/env python3
"""
KTMB RFQ watcher.

Fetches the KTMB eProcurement RFQ list, keeps only supply/delivery RFQs
(no service / maintenance / installation / construction work), remembers
which RFQs it has already seen, and sends a notification for new ones.

Usage:
    python ktmb_rfq_watch.py              # normal run
    python ktmb_rfq_watch.py --dry-run    # print only, no notify, no state saved
    python ktmb_rfq_watch.py --show-all   # also print every RFQ with its category
"""
import argparse
import json
import os
import re
import smtplib
import sys
import time
from datetime import date, datetime, timedelta, timezone
from email.message import EmailMessage
from pathlib import Path
from urllib.parse import quote, urljoin

import requests
from bs4 import BeautifulSoup

from rfq_detail import (append_log, fetch_detail, parse_detail, summary_text, write_report)
from rfq_excel import fill_template, project_id, short_title

URL = "https://form.ktmb.com.my/eproc/eProc/index.php?module=weba&cat=1"
STATE_FILE = Path(os.getenv("RFQ_STATE_FILE", "seen_rfqs.json"))
MYT = timezone(timedelta(hours=8))

# ---------------------------------------------------------------------------
# Keywords live in keywords.txt (edit it on GitHub). These are only the fallback
# used when that file is missing or a section is empty.
# ---------------------------------------------------------------------------
DEFAULT_SUPPLY = ["supply", "supplies", "supplying", "deliver", "purchase", "procure", "bekal",
                  "membekal", "hantar", "menghantar", "penghantaran", "pembelian", "membeli"]
DEFAULT_WORK = ["maintenance", "maintain", "service", "repair", "restoration", "install", "construct",
                "consultancy", "audit", "inspection", "upgrad", "commissioning", "refurbish", "renovat",
                "painting", "waterproofing", "baikpulih", "penyelenggaraan", "penyenggaraan",
                "perkhidmatan", "perkh", "pemasangan", "pembinaan", "pembaikan", "kerja", "servis", "penyelengaraan"]
KEYWORDS_FILE = Path(os.getenv("RFQ_KEYWORDS_FILE") or Path(__file__).with_name("keywords.txt"))


def load_keywords():
    sections, current, mode = {"supply": [], "work": []}, None, "strict"
    if KEYWORDS_FILE.exists():
        for line in KEYWORDS_FILE.read_text(encoding="utf-8-sig").splitlines():
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            if re.fullmatch(r"mode\s*=\s*(strict|review)", line, re.I):
                mode = line.split("=")[1].strip().lower()
            elif line.lower() in ("[supply]", "[work]"):
                current = line.strip("[]").lower()
            elif current:
                sections[current].append(line.lower())
    supply = sections["supply"] or DEFAULT_SUPPLY
    work = sections["work"] or DEFAULT_WORK
    return (re.compile("|".join(re.escape(w) for w in supply), re.I),
            re.compile("|".join(re.escape(w) for w in work), re.I), len(supply), len(work), mode)


SUPPLY_RE, WORK_RE, N_SUPPLY, N_WORK, MODE = load_keywords()

# A work word that only DESCRIBES the goods being supplied is not work:
# "maintenance spare parts", "service kit", "construction materials", "alat ganti", "spare parts for maintenance of ..."
_NOUNS = (r"(spare|spares|part|parts|kit|kits|tool|tools|equipment|material|materials|consumable|consumables|"
          r"item|items|accessor\w*|supplies|set|sets|gauge|gauges|vehicle|vehicles)")
GOODS_PHRASE_RE = re.compile(
    r"\b(maintenance|servicing|service|repair|inspection|testing|test|construction|calibration)\s+" + _NOUNS + r"\b"
    r"|\binstallation\s+(kit|kits|accessor\w*)\b"
    r"|\b(alat|peralatan|bahan|kit|bahagian|komponen)\s+(ganti\s+)?(untuk\s+)?"
    r"(penyelenggaraan|penyenggaraan|penyelengaraan|servis|pembaikan)\b"
    r"|\balat\s+ganti\b"
    r"|\b(spare\s+parts?|parts?|tools?|materials?|equipment|kit|consumables?)\s+(for|used\s+for|untuk)\s+"
    r"(\w+\s+){0,3}(maintenance|repair|servicing|service|penyelenggaraan)\b",
    re.I,
)


def has_work(text):
    return bool(WORK_RE.search(GOODS_PHRASE_RE.sub(" ", text)))


# ----------------------------- fetching / parsing -----------------------------
def fetch(verify=True):
    last = None
    for attempt in range(3):
        try:
            resp = requests.get(
                URL,
                headers={"User-Agent": "Mozilla/5.0 (rfq-watch)"},
                timeout=30,
                verify=verify,
            )
            resp.raise_for_status()
            return resp.text
        except requests.RequestException as exc:
            last = exc
            time.sleep(5 * (attempt + 1))
    raise RuntimeError(f"Could not fetch KTMB page: {last}")


def parse_date(text):
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", text or "")
    if not m:
        return None
    day, month, year = map(int, m.groups())
    try:
        return date(year, month, day)
    except ValueError:
        return None


def parse_rows(html):
    """Return one dict per RFQ row. Expects the 10-column table KTMB uses:
    No, RFQ Number, Title, Description, Price, Site Visit, Briefing,
    Last Date to Purchase, Submission Closing Date, Details(link)."""
    soup = BeautifulSoup(html, "html.parser")
    rows = []
    for tr in soup.find_all("tr"):
        tds = tr.find_all("td")
        if len(tds) < 9:
            continue
        cells = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)) for td in tds]
        if not re.fullmatch(r"\d+\.?", cells[0]):
            continue
        link = tds[-1].find("a", href=True)
        rows.append(
            {
                "rfq": cells[1],
                "title": cells[2],
                "desc": cells[3],
                "price": cells[4],
                "site_visit": cells[5],
                "last_purchase": cells[7],
                "closing": cells[8],
                "url": urljoin(URL, link["href"]) if link else URL,
            }
        )
    return rows


def classify(row):
    text = f"{row['title']} {row['desc']}"
    has_supply = bool(SUPPLY_RE.search(text))
    work = has_work(text)
    if has_supply and not work:
        return "MATCH"
    if has_supply and work and MODE == "review":
        return "REVIEW"
    return "SKIP"  # strict mode: any work word (installation, service...) drops the RFQ


def excluded_for_work(row):
    """Supply RFQs dropped only because of a work word; listed in the log so you can audit the filter."""
    text = f"{row['title']} {row['desc']}"
    return MODE == "strict" and bool(SUPPLY_RE.search(text)) and has_work(text)


def is_open(row, today):
    deadline = parse_date(row["last_purchase"])
    return deadline is None or deadline >= today


SKIP_FILE = Path(__file__).with_name("skip.txt")  # optional: RFQ numbers you no longer want reminders for
REMIND_WORKING_DAYS = 2


def working_days_left(deadline, today):
    """Mon-Fri days after today up to the deadline (public holidays are not known)."""
    return sum((today + timedelta(d)).weekday() < 5 for d in range(1, (deadline - today).days + 1))


def excel_link(name):
    """Link to the file on GitHub; only known when running inside GitHub Actions."""
    repo = os.getenv("GITHUB_REPOSITORY")
    if not (repo and name):
        return None
    return f"https://github.com/{repo}/blob/{os.getenv('GITHUB_REF_NAME') or 'main'}/excel/{quote(name)}"


def compact(row, today, label):
    """Returns (title, body, urgent) for one short phone alert."""
    d = row.get("detail") or {}
    pid = project_id(row["rfq"]) or row["rfq"]
    buy, sub = parse_date(row["last_purchase"]), parse_date(row["closing"])
    short = lambda x: f"{x.day}/{x.month}" if x else "?"
    urgent = bool(buy) and working_days_left(buy, today) <= REMIND_WORKING_DAYS
    left = ""
    if buy:
        n = (buy - today).days
        left = " (TODAY)" if n == 0 else f" ({n} day{'s' if n != 1 else ''})"
    items = d.get("items") or []
    head = [label, pid] + ([f"{len(items)} item{'s' if len(items) != 1 else ''}"] if items else []) + [f"RM{row['price']}"]
    lines = [short_title(row) or row["title"][:40], f"Buy by {short(buy)}{left} | Submit {short(sub)}"]
    if row["cat"] == "REVIEW":
        lines.append("REVIEW: also mentions installation/service work")
    if d.get("error"):
        lines.append("Could not read the details. Open the RFQ and check.")
    else:
        if d.get("pic") or d.get("phone"):
            lines.append(f"PIC: {d.get('pic') or '-'} {d.get('phone') or ''}".strip())
        visit = d.get("site_visit") or row.get("site_visit") or ""
        lines.append(f"Delivery fee: {'YES' if d.get('delivery_lines') else 'no'}")
        if re.search(r"\d", visit):
            when = parse_date(visit.split()[0])
            note = "DATE PASSED, check if you can still quote" if when and when < today else "check if compulsory"
            lines.append(f"SITE VISIT: {visit} ({note})")
        if not items:
            lines.append("Items: none read, open the RFQ")
        elif len(items) <= 2:
            lines += [f"{i['qty']} {i['uom']} x {i['description'][:60]}" for i in items]
        else:
            def qty(i):
                try:
                    return float(i["qty"].replace(",", ""))
                except ValueError:
                    return 0
            top = max(items, key=qty)
            lines.append(f"Biggest qty: {top['qty']} x {top['description'][:40]}")
    if urgent:
        lines.append("Document opens 3 hours after payment, pay early.")
    return " | ".join(head), "\n".join(lines), urgent


def send_compact(row, today, label):
    """One alert per RFQ. Tapping it opens the Excel (or the RFQ page if there is none)."""
    title, body, urgent = compact(row, today, label)
    link = excel_link(row.get("excel")) or row["url"]
    if row.get("excel"):
        body += "\nTap to open the Excel (ready in about 1 minute)"
    print(f"\n{title}\n{body}\n{link}")
    return notify(title, body, click=link, priority="high" if urgent else None)


def skipped_rfqs():
    if not SKIP_FILE.exists():
        return set()
    return {l.strip().upper() for l in SKIP_FILE.read_text(encoding="utf-8-sig").splitlines()
            if l.strip() and not l.startswith("#")}


def existing_excel(row):
    pid = project_id(row["rfq"])
    found = sorted(Path("excel").glob(f"RFQ-{pid}-*.xlsx")) if pid else []
    return found[0].name if found else None


def send_reminders(rows, state, today, args, just_alerted):
    """One reminder per day while a tracked supply RFQ has <= 2 working days left to buy."""
    skip = skipped_rfqs()
    for r in rows:
        buy = parse_date(r["last_purchase"])
        entry = state["seen"].get(r["rfq"])
        if (r["cat"] == "SKIP" or r["rfq"] in just_alerted or entry is None or not buy or buy < today
                or working_days_left(buy, today) > REMIND_WORKING_DAYS
                or entry.get("reminded") == today.isoformat()
                or {r["rfq"].upper(), (project_id(r["rfq"]) or "").upper()} & skip):
            continue
        r["detail"] = get_detail(r, args)
        r["excel"] = existing_excel(r)
        configured, ok = send_compact(r, today, "CLOSING")
        if configured and ok:
            entry["reminded"] = today.isoformat()


def get_detail(row, args):
    """Read the RFQ detail page. Never raises: errors come back as {'error': ...}."""
    try:
        if args.detail_file:
            html = Path(args.detail_file).read_text(encoding="utf-8")
        else:
            html = fetch_detail(row["url"], verify=not args.insecure)
        return parse_detail(html)
    except Exception as exc:  # keep the alert flowing even if the detail page is odd
        return {"error": str(exc)}


# ----------------------------------- state ------------------------------------
def load_state():
    if STATE_FILE.exists():
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    return {"seen": {}}


def save_state(state):
    STATE_FILE.write_text(
        json.dumps(state, indent=2, ensure_ascii=False, sort_keys=True),
        encoding="utf-8",
    )


# -------------------------------- notifications --------------------------------
def notify(subject, body, click=None, priority=None):
    """Send through every configured channel.
    Returns (configured, ok): whether any channel is set up, and whether all
    configured channels delivered."""
    configured, ok = False, True

    topic = os.getenv("NTFY_TOPIC")
    if topic:
        configured = True
        try:
            server = os.getenv("NTFY_SERVER", "https://ntfy.sh").rstrip("/")
            r = requests.post(
                f"{server}/{topic}",
                data=body.encode("utf-8"),
                headers={k: v for k, v in {
                    "Title": subject.encode("ascii", "replace").decode(),
                    "Click": click,
                    "Priority": priority,
                }.items() if v},
                timeout=20,
            )
            r.raise_for_status()
            print(f"ntfy: message accepted by the server (HTTP {r.status_code}).")
        except requests.RequestException as exc:
            print(f"ntfy failed: {exc}", file=sys.stderr)
            ok = False

    token, chat = os.getenv("TELEGRAM_BOT_TOKEN"), os.getenv("TELEGRAM_CHAT_ID")
    if token and chat:
        configured = True
        try:
            r = requests.post(
                f"https://api.telegram.org/bot{token}/sendMessage",
                json={
                    "chat_id": chat,
                    "text": f"{subject}\n\n{body}\n{click or ''}"[:4000],
                    "disable_web_page_preview": True,
                },
                timeout=20,
            )
            r.raise_for_status()
        except requests.RequestException as exc:
            print(f"Telegram failed: {exc}", file=sys.stderr)
            ok = False

    host, mail_to = os.getenv("SMTP_HOST"), os.getenv("MAIL_TO")
    if host and mail_to:
        configured = True
        try:
            msg = EmailMessage()
            msg["Subject"] = subject
            msg["From"] = os.getenv("MAIL_FROM") or os.getenv("SMTP_USER", "")
            msg["To"] = mail_to
            msg.set_content(f"{body}\n{click}" if click else body)
            with smtplib.SMTP(host, int(os.getenv("SMTP_PORT", "587")), timeout=30) as smtp:
                smtp.starttls()
                if os.getenv("SMTP_USER"):
                    smtp.login(os.getenv("SMTP_USER"), os.getenv("SMTP_PASS", ""))
                smtp.send_message(msg)
        except (smtplib.SMTPException, OSError) as exc:
            print(f"Email failed: {exc}", file=sys.stderr)
            ok = False

    if not configured:
        print("::error::NO NOTIFICATION SENT. The GitHub secret NTFY_TOPIC is missing or empty. "
              "Settings > Secrets and variables > Actions > New repository SECRET, name NTFY_TOPIC.")
    elif not ok:
        print("::error::A notification channel failed. See the lines above.")
    return configured, ok


# ------------------------------------ main -------------------------------------
def main():
    ap = argparse.ArgumentParser(description="KTMB RFQ watcher")
    ap.add_argument("--dry-run", action="store_true", help="print only; no notification, no state saved")
    ap.add_argument("--show-all", action="store_true", help="print every RFQ with its category")
    ap.add_argument("--notify-existing", action="store_true", help="on first run, also notify for currently open matches")
    ap.add_argument("--insecure", action="store_true", help="skip TLS certificate verification")
    ap.add_argument("--file", help="parse a saved HTML file instead of fetching (for testing)")
    ap.add_argument("--detail-file", help="parse this saved detail page for every RFQ (for testing)")
    ap.add_argument("--excel-for", metavar="RFQ_NO", help="build the Excel for this RFQ number (any category) and stop")
    ap.add_argument("--today", help="override today's date, YYYY-MM-DD (for testing)")
    args = ap.parse_args()

    today = date.fromisoformat(args.today) if args.today else datetime.now(MYT).date()

    if (args.excel_for or "").strip().lower() == "test":  # type "test" in the Run workflow box
        configured, ok = notify("KTMB RFQ watcher test", "If you can read this on your phone, alerts work.")
        return 0 if (configured and ok) else 6

    try:
        html = Path(args.file).read_text(encoding="utf-8") if args.file else fetch(verify=not args.insecure)
    except RuntimeError as exc:
        print(str(exc), file=sys.stderr)
        if not args.dry_run:
            notify("KTMB RFQ watcher could not reach the site", f"{exc}\n\nIt will try again on the next scheduled run.")
        return 4
    rows = parse_rows(html)

    if not rows:
        msg = ("The watcher found 0 RFQ rows. Either KTMB changed the page layout "
               "or the site blocked the request. Check the page manually.")
        print(msg, file=sys.stderr)
        if not args.dry_run:
            notify("KTMB RFQ watcher problem", msg)
        return 2

    for row in rows:
        row["cat"] = classify(row)

    if args.excel_for:
        target = args.excel_for.strip().upper()
        match = [r for r in rows if r["rfq"].upper() == target]
        if not match:
            print(f"{args.excel_for} is not on the RFQ list right now (closed or removed). "
                  f"Listed: {', '.join(r['rfq'] for r in rows)}", file=sys.stderr)
            return 5
        r = match[0]
        r["detail"] = get_detail(r, args)
        write_report(r, r["detail"])
        append_log(r, r["detail"])
        path = fill_template(r, r["detail"], today)
        print("Excel written:", path)
        r["excel"] = path.name
        send_compact(r, today, "EXCEL READY")
        return 0

    first_run = not STATE_FILE.exists()
    state = load_state()
    new_rows = [r for r in rows if r["rfq"] not in state["seen"]]
    relevant = [r for r in new_rows if r["cat"] != "SKIP" and is_open(r, today)]
    if first_run and not args.notify_existing:
        relevant = []

    print(f"Keywords loaded: {N_SUPPLY} supply, {N_WORK} work, mode={MODE}.")
    dropped = [r for r in rows if excluded_for_work(r)]
    if dropped:
        print("Dropped because of a work word (check keywords.txt if one of these is really supply): "
              + ", ".join(r["rfq"] for r in dropped))
    print(f"{len(rows)} RFQs on page, {len(new_rows)} new, "
          f"{sum(r['cat'] != 'SKIP' for r in rows)} supply/delivery.")
    if args.show_all:
        for r in rows:
            flag = "NEW" if r in new_rows else "   "
            print(f"  {flag} {r['cat']:6} {r['rfq']:15} {r['title'][:70]}")
    for r in relevant:
        r["detail"] = get_detail(r, args)

    if args.dry_run:
        for r in relevant:
            title, body, _ = compact(r, today, "NEW")
            print(f"\n{title}\n{body}")
        return 0

    for r in relevant:
        write_report(r, r["detail"])
        append_log(r, r["detail"])
        try:
            r["excel"] = fill_template(r, r["detail"], today).name
        except Exception as exc:  # the alert must still go out
            print(f"Excel not created for {r['rfq']}: {exc}", file=sys.stderr)

    if first_run:
        total = sum(r["cat"] != "SKIP" for r in rows)
        configured, _ = notify(
            "KTMB RFQ watcher is on",
            f"Setup OK. Tracking {len(rows)} RFQs ({total} supply/delivery).",
        )
        if not configured:
            print("No notifier configured (set NTFY_TOPIC, Telegram or SMTP variables).", file=sys.stderr)

    failed = set()
    for r in relevant:
        configured, ok = send_compact(r, today, "NEW")
        if not (configured and ok):
            failed.add(r["rfq"])

    for r in new_rows:
        if r["rfq"] in failed:
            continue  # not marked as seen, so the next run retries it
        state["seen"][r["rfq"]] = {
            "first_seen": today.isoformat(),
            "title": r["title"],
            "category": r["cat"],
        }
    if not first_run or args.notify_existing:
        send_reminders(rows, state, today, args, {r["rfq"] for r in relevant})
    save_state(state)
    if failed:
        print("Some alerts were not delivered; they will be retried on the next run.", file=sys.stderr)
        return 3
    return 0


if __name__ == "__main__":
    sys.exit(main())
