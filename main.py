import argparse
import logging
import sys
from datetime import date
from pathlib import Path

from config import DOWNLOADS_DIR, LOGS_DIR, ensure_dirs, load_config
from dates import report_range, to_site_format
from master import write_master
from master_files import template_for
from scraper import download_reports
from transform import build_pivot

log = logging.getLogger("main")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Stockist report automation")
    parser.add_argument(
        "--date",
        type=date.fromisoformat,
        default=date.today(),
        help="Pretend today is this date (YYYY-MM-DD), for testing",
    )
    parser.add_argument("--headed", action="store_true", help="Show the browser window")
    return parser.parse_args()


def setup_logging(run_date: date) -> None:
    handlers: list[logging.Handler] = [
        logging.FileHandler(LOGS_DIR / f"run_{run_date.isoformat()}.log", encoding="utf-8")
    ]
    # No console when started from the desktop app (pythonw), so stdout is None there.
    if sys.stdout is not None:
        handlers.append(logging.StreamHandler(sys.stdout))
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s", handlers=handlers)


def run(today: date, headed: bool = False) -> tuple[Path, list[str]]:
    """Returns the master file written and the names of reports that had no results."""
    config = load_config()
    headless = config.headless and not headed
    log.info("config loaded (site=%s, user=%s, headless=%s)", config.site_url, config.username, headless)
    log.info("run date: %s", today.isoformat())

    from_date, to_date = report_range(today)
    log.info("report range: %s to %s", to_site_format(from_date), to_site_format(to_date))

    download_dir = DOWNLOADS_DIR / today.isoformat()
    files, empty_reports = download_reports(
        config, headless, to_site_format(from_date), to_site_format(to_date), download_dir
    )
    for name, path in files.items():
        log.info("%s -> %s", name, path)

    pivot, customer_info = build_pivot(list(files.values()))
    pivot_path = download_dir / "pivot.xlsx"
    pivot.to_excel(pivot_path)
    log.info("pivot saved for checking: %s", pivot_path)

    out = write_master(pivot, to_date, template_for(from_date), customer_info)
    if empty_reports:
        log.info("reports with no results: %s", ", ".join(empty_reports))
    log.info("done")
    return out, empty_reports


def main() -> int:
    args = parse_args()
    ensure_dirs()
    setup_logging(args.date)
    run(args.date, args.headed)
    return 0


if __name__ == "__main__":
    sys.exit(main())
