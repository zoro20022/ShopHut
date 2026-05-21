# Should-Cost & Vendor Analysis Dashboard

Interactive 3-tab dashboard for plant × vendor × material should-cost analysis.

---

## First-time setup (one minute)

1. **Install Python 3.10 or newer** from <https://python.org>
   - On Windows: tick **"Add Python to PATH"** during install.
2. **Drop your source files** into the `data/` folder. See `data/README.txt`
   for the list of expected files (filenames are matched by pattern, so
   date-stamped exports like `RFQ_Dump (4_24_2026...).xlsx` work fine).

## To run

- **Windows** — double-click **`run.bat`**
- **Mac / Linux** — double-click **`run.sh`**
  (if double-click does nothing: open Terminal, `cd` to this folder, run `./run.sh`)

The first launch installs dependencies (~1 minute). Subsequent launches are instant.
Your browser will open automatically at **http://localhost:8050**.

Keep the terminal window open while using the dashboard. Close it (or press Ctrl+C)
to stop the server.

---

## What's inside

| File | Purpose |
|---|---|
| `dashboard.py`     | The whole app — ETL + Dash UI in one script. |
| `requirements.txt` | Python dependencies (pandas, dash, openpyxl, numpy). |
| `run.bat` / `run.sh` | One-click launchers; create venv, install deps, open browser. |
| `data/`            | Drop all Excel + CSV source files here. |

## The three tabs

- **Objective A** — Plant × Vendor × Material detailed cost breakdown,
  with Daily / Weekly / Monthly granularity.
- **Objective B** — Aggregated should-cost vs SAP buying price (one row per combo).
- **Objective C** — Global cross-cluster benchmarking matrix
  (all plants × all vendor clusters).

Each tab supports:
- **Scope**: Plant / State / Cluster (loops every plant in the group)
- **Vendor + Material**: pick one or `— All —` (cartesian loop)
- **Date range** pickers
- **Download CSV** of the table currently on screen

---

## Troubleshooting

- *"Python not found"* → Install from python.org and re-tick "Add to PATH".
- *"FileNotFoundError: No file matches: ..."* → A required source file is
  missing from `data/`. Check `data/README.txt`.
- *Browser doesn't open* → Open <http://localhost:8050> manually.
- *Port 8050 already in use* → The script auto-picks the next free port;
  read the printed URL.
