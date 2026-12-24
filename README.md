# Stockist Report Automation

Logs into the Indian Oil stockist portal, exports the **Secondary Sales Detail** and **Pending Secondary Sales** reports (1st of the month to yesterday), builds the Customer Name × Customer Group pivot, and writes it into a dated copy of the master file.

## One-time setup (Windows)

1. Install uv (run in PowerShell):
   ```powershell
   powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
   ```
   Close and reopen PowerShell afterwards.
2. In this folder, install everything:
   ```powershell
   uv sync
   uv run playwright install chromium
   ```
3. Copy `.env.example` to `.env` and fill in the site URL, username and password. Put values with special characters in single quotes, e.g. `SITE_PASSWORD='p@ss#1'`. Keep `HEADLESS=false`, because the site blocks hidden browsers.
4. Put the master file in `masters/` named exactly `1.1, Master Data.xlsx`.
5. Create the desktop shortcut:
   ```powershell
   powershell -ExecutionPolicy ByPass -File create_shortcut.ps1
   ```

## Using the app

Double-click **Stockist Report** on the desktop.

- **RUN** downloads both reports and creates `masters/Master Data dd-mm-yyyy.xlsx`, dated with the last day of data. A Chrome window opens and works by itself; don't click in it. On the 1st of a month it pulls the whole previous month into the previous month's master.
- **Upload new master file** replaces the master template. The old one is kept as `1.1, Master Data (backup yyyy-mm).xlsx`.
- The first time the app is opened in a new month, it asks for the new month's master. Choose **No** to skip for that month.
- **Open result file** opens the finished Excel after a run.

If something fails, details are in `logs/` and screenshots in `screenshots/`.

## Command line (for troubleshooting)

```powershell
uv run python main.py                     # same as clicking RUN
uv run python main.py --date 2026-12-19   # pretend today is a given date
```
