# KTMB RFQ watcher

Checks https://form.ktmb.com.my/eproc/eProc/index.php?module=weba&cat=1 and notifies you
about NEW RFQs that are supply / delivery only.

Categories in the notification:
- **MATCH**  supply/delivery wording and no service/maintenance/installation/construction wording.
- **REVIEW** supply/delivery wording but also work wording (e.g. "supply, delivery and installation"). Read it before deciding.
- Everything else is ignored.

Only RFQs whose "last date to purchase" has not passed are sent.

## Setup (GitHub Actions, free, nothing to keep running)

1. Create a **private** GitHub repository and upload `ktmb_rfq_watch.py`, `requirements.txt`,
   and `rfq-watch.yml` (the workflow file must be at `.github/workflows/rfq-watch.yml`).
2. Pick a notification channel and add it under Settings > Secrets and variables > Actions:
   - **ntfy (easiest):** install the ntfy app, subscribe to a long random topic name, and add secret `NTFY_TOPIC` with that name.
   - **Telegram:** create a bot with @BotFather, add secrets `TELEGRAM_BOT_TOKEN` and `TELEGRAM_CHAT_ID`.
3. Go to the Actions tab, open "KTMB RFQ watch", click "Run workflow". You should get a "watcher is on" message.
   If you do not, the setup is broken; fix it before trusting it.

## Run on your own PC instead

```
pip install -r requirements.txt
set NTFY_TOPIC=your-topic          (Windows)   |   export NTFY_TOPIC=your-topic   (Mac/Linux)
python ktmb_rfq_watch.py
```
Schedule it with Windows Task Scheduler or cron. Email is also supported there via
`SMTP_HOST`, `SMTP_PORT`, `SMTP_USER`, `SMTP_PASS`, `MAIL_TO`.

## Useful flags

- `--dry-run --show-all` see every RFQ and how it was classified, without notifying or saving anything.
- `--notify-existing` on the first run, also send the currently open matches.

## Tuning the filter

Edit `SUPPLY_WORDS` and `WORK_WORDS` near the top of `ktmb_rfq_watch.py`.
The filter is keyword based on title and description, so it can miss oddly worded RFQs.
Skim the `--show-all` output now and then.

## Known limits

- Covers the RFQ list only, not the separate Tender list (cat=2).
- If KTMB changes the page layout and the script finds 0 rows, it sends you a problem alert.
- GitHub may block scheduled runs if the repo has no activity for 60 days; the state-file commits normally keep it alive, but check the Actions tab occasionally.

## RFQ details and Excel (v3)

For every new supply/delivery RFQ the watcher also:
- reads the RFQ detail page (items, quantity, deadlines, site visit, person in charge) and puts it in the phone alert,
- saves `reports/<RFQ>.md` and adds the items to `rfq_log.csv`,
- fills your ARFT template (`RFQ-CXXXXXX_Project_name.xlsx`) and saves it in `excel/` as `RFQ-C<yymmdd>-<short title>.xlsx` (22 Dec 2026 = `RFQ-C261222-...`).

Project ID is filled from the RFQ number (KTM30003697 = K3-03697).
Left blank on purpose in the Excel: all prices and suppliers, incoterms, warranty, validity.
The RFQ's delivery-charge line is not in the parts list; it is noted under "Delivery term".

Build the Excel for any RFQ on the page (even one the filter skipped):
Actions tab > KTMB RFQ watch > Run workflow > type the RFQ number (e.g. KTM30003697) > Run.
The file appears in the `excel/` folder a minute later. Open only works while the RFQ is still listed.

To change the template, replace `RFQ-CXXXXXX_Project_name.xlsx` in the repo with your new version
(keep the same layout: item row 10, totals row below it).

## Alerts and reminders

- One short alert per new supply RFQ. Tap it to open the Excel on GitHub (you must be logged in on the phone).
- A "CLOSING" reminder once a day while there are 2 working days or less left to buy the document.
  Public holidays are not taken into account.
- To stop reminders for an RFQ (already bought, or not interested), add its number (KTM30004185 or K3-04185)
  on its own line in a file called `skip.txt`.
- Excel: quantities are copied to the selling and all three supplier blocks. Type a supplier's USD price and the
  RM cost and total calculate from the USD rate in cell Q6. If the quote is already in RM, type over the RM cell.

## Office web page

`site_build.py` turns `rfq_log.csv` into one page, published with GitHub Pages after every run.
Turn it on once: Settings -> Pages -> Source: **GitHub Actions**. Needs a public repo on the free GitHub plan.
Anyone who has the link can see the page.
