# Loss Recovery Tracker – web app

A small Streamlit app that reads and writes your Excel tracker directly.
The workbook in OneDrive stays the single source of truth; the app just gives you a
phone-friendly way to type daily P&L and see the monthly target chart.

## Files

| File | What it is |
|---|---|
| `app.py` | The web app (Streamlit) |
| `tracker_core.py` | Reads the workbook, recalculates the summary, writes entries back |
| `run.sh` | Starts the app on `http://127.0.0.1:8501` |
| `tracker.env` | Holds `TRACKER_PASSWORD` (keep private; it is git-ignored) |
| `backups/` | A copy of the workbook is saved before every change (last 60 kept) |
| `.venv/` | Python environment |

The workbook path is `~/OneDrive/Trading_Loss_Recovery_Tracker_2027_2032.xlsx`.
Override it with `TRACKER_FILE=/path/to/file.xlsx` in `tracker.env` if needed.

## Run it

```bash
cd ~/tracker-app
./run.sh
```

Open http://127.0.0.1:8501 and log in with the password in `tracker.env`.
To change the password, edit `tracker.env` and restart.

## What you can do in the app

- **Headline numbers**: amount to recover, recovered so far, remaining, % recovered,
  ahead/(behind) plan, plan completion date, days target hit.
- **Month view**: defaults to the current month (or January 2027 before tracking starts).
  Two charts: daily P&L against the daily target, and cumulative P&L against the
  cumulative target for the month.
- **Enter today's P&L**: pick a trading day, type the net P&L (losses negative), save.
- **Edit this month**: correct any day in a table; clear a cell for holidays.
- **Monthly targets**: change the daily target per month, same as the yellow cells in Excel.

Every save writes only the cells that changed. Formulas and formatting in the
workbook are kept, and Excel recalculates everything the next time the file opens.

## Important: using the workbook with Excel

- **Close the workbook in Excel before saving from the app.** Excel does not reload
  a file that changes underneath it, and if Excel is open when it next saves, it will
  overwrite the app's changes. The app checks for Excel's lock file and refuses to save
  if it finds one (a best-effort check).
- To see the app's changes in Excel, open the file again after saving.
- Keep the file in OneDrive so it stays synced. Wait for OneDrive to finish syncing
  before opening it on another device.

## Making it reachable on a public domain

The app listens only on your Mac (`127.0.0.1`). A tunnel gives it a public HTTPS URL.
Because it shows your P&L, **keep the password, and do not share the tunnel link
publicly**.

**Quick option (temporary URL, no account needed):**

```bash
brew install cloudflared
cloudflared tunnel --url http://127.0.0.1:8501
```

It prints a `https://something.trycloudflare.com` address. The address changes each time
you restart the tunnel, and your Mac must stay awake and online.

**Stable address on your own domain (Cloudflare free plan):** create a named tunnel
in Cloudflare Zero Trust, point a hostname such as `tracker.yourdomain.com` at
`http://127.0.0.1:8501`, and optionally add Cloudflare Access (email login) in front of it.
Ask for step-by-step help if you want this.

## Limits to know about

- The app runs only while your Mac is on and `run.sh` is running. For a 24/7 version
  the file would need to live in cloud storage with the app hosted in the cloud
  (this needs the Microsoft Graph API and a different setup).
- The numbers in the app are calculated by the app, using the same rules as the
  workbook's formulas. The workbook's own cached values are refreshed by Excel
  when you open it.
- Tax and loss set-off rules are not covered here. Check them with your CA, as the
  workbook notes say.
