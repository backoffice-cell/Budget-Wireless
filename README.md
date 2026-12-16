# Budget Wireless – Commission Dashboard

Static dashboard (no build step) with three views: **Store Summary**, **Employee Summary**, **Store & Employee**.
It recalculates commissions from the raw monthly workbook using the plan rules, and reconciles every employee row against the workbook's own *Total Commission*.

## Publish on GitHub Pages
1. Create a repo and push these files to `main`.
2. Settings → Pages → Deploy from branch → `main` / `(root)`.
3. Open `https://<user>.github.io/<repo>/`.

## Add a new month
- **Permanent:** drop the workbook into `data/` and add its filename to `data/manifest.json`; commit and push.
- **Ad hoc:** click **Upload month (.xlsx)** in the page (nothing leaves your browser).

The workbook must keep the layout of `Budget Wireless Monthly Plan` (headers such as *Store Code*, *Employee Name*, *Activations Count As per the EOM MTD*, *Cancellations / Disconnects*, *Fee Collected $25 (Q) With 2nd Month Bill Payment*, *Accessory Sales*, *AirPods Sales*). Store plans, exemptions and exempt employees are read from `Plan, Tier and Exemptions`.

## Plan logic (js/engine.js)
- Store tier = store's total gross activations vs goals (Plan 1: 110/85/70, Plan 2: 90/70/50); accessory tier = store's total accessory sales vs goals.
- Qualifying acts (fee collected + 2nd month paid) earn the tier rate ($8/$6/$4); all other net acts earn $3, only if the store hit a tier.
- Accessory payout = employee accessory sales x tier % (20/15/10). AirPods = $3 each.
- Exempt (new) stores are guaranteed at least Tier 3 rates. Exempt employees count toward store totals but are not paid.
- **Plan rules** is admin-only (masked password prompt). It is a client-side gate on a static site: it deters casual edits but is not real security. To change the password, replace `PH` in `index.html` with `printf "%s" "NewPass" | sha256sum`.
- In Plan rules the admin can tick any employee to withhold payout; workbook exemptions are permanent.
- Capture image works only when a particular store or employee is selected.

Open via a web server (Pages, or `python3 -m http.server`) so `data/` can load; if opened as a local file, use Upload.
