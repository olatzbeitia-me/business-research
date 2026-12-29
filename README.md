# business-research

An automated intelligence bot that surfaces easy, profitable global business models I can realistically replicate in the UK — built for a working mum who needs flexible, low-capital side hustles.

## What it does

Runs three times a week and scans globally for emerging, trending, or underreported business models. For each one it produces:

- **What it is** — plain-English explanation of how it works and makes money
- **Why it's profitable** — margins, pricing, demand drivers, moat
- **Working-mum fit score** — flexibility, startup effort, time-per-week (scored /10)
- **Replication roadmap** — the minimum viable version, skills/resources, realistic costs
- **Verdict** — Strong opportunity · Worth watching · Not suitable, with the reason why

### Filtering rules (a model must pass all three)
1. Can be run as a **side hustle**, not a full-time operation from day one
2. **Proven profitable somewhere right now** — not theoretical
3. **No constant availability or in-person presence** that clashes with family life

### Market updates
Featured models are tracked in [`WATCHLIST.md`](./WATCHLIST.md). When one shows a significant shift — new competition, regulation, a viral spike, or a notable founder outcome — it's flagged in the next report as **[MARKET UPDATE]**.

### Email notifications (standing instruction)
**At the end of every update, email the full refreshed content to olatzbeitia@gmail.com — fully auto-sent.**
1. Write that run's complete content (model breakdowns, revenue figures, action plans, any `[MARKET UPDATE]` flags — not just a link) to `notifications/YYYY-MM-DD.html`.
2. Auto-send it:
   ```bash
   python3 scripts/send_report_email.py --subject "Business Model Scan — YYYY-MM-DD" --html-file notifications/YYYY-MM-DD.html
   ```
   The script sends via **Resend** (HTTPS — works in the web environment) or **Gmail SMTP** (local), whichever credential is set. Setup: [`notifications/README.md`](./notifications/README.md).
3. **Fallback:** if the script exits non-zero (no credential configured), create a ready-to-send **Gmail draft** with the same content so nothing is missed.

## Reports

Each session's scan lives in [`reports/`](./reports), dated.

| Date | Report | Headline picks |
|------|--------|----------------|
| 2026-07-21 | [reports/2026-07-21-spreadsheet-30-day-launch-plan.md](./reports/2026-07-21-spreadsheet-30-day-launch-plan.md) | **Action plan** — 30-day Etsy spreadsheet-template launch (Pretty Arrow's playbook + UK reseller/tax niche) |
| 2026-07-21 | [reports/2026-07-21-real-revenue-case-studies.md](./reports/2026-07-21-real-revenue-case-studies.md) | **Named businesses + verified revenue** — Emily Odio-Sutton ($560k POD), Pretty Arrow ($125k), Jess Morton (£118k Vinted) |
| 2026-07-21 | [reports/2026-07-21.md](./reports/2026-07-21.md) | Model overview — UGC creator · Etsy digital downloads · Vinted flipping |

## Templates

Ready-to-use spreadsheets for the reseller niche live in [`templates/`](./templates) — open any in Google Sheets in one click. The **Reseller Starter Bundle**: a **Profit & Inventory Tracker** (log items → auto profit/ROI/dashboard/tax) and a **Pricing Calculator** (target-profit → listing price, after fees/postage). See [`templates/README.md`](./templates/README.md).

## Structure

```
reports/YYYY-MM-DD.md   One report per session
templates/              Ready-to-use spreadsheets (Reseller Starter Bundle)
notifications/          Emailed update payloads + send setup
WATCHLIST.md            Models under monitoring for market updates
README.md               This file — how the bot works + report index
```
