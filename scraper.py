import logging
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

from playwright.sync_api import Page, sync_playwright

from config import SCREENSHOTS_DIR, Config

log = logging.getLogger("scraper")

STOCKIST_DASHBOARD_URL = (
    "https://reports.px.indianoil.in/analytics/saw.dll?dashboard"
    "&PortalPath=%2Fshared%2FLubes%2F_portal%2FStockist%20Reports"
)
REPORT_SECTION_TAB = "Secondary Sales Report"
SECONDARY_SALES_DETAIL = "Secondary Sales Detail"
PENDING_SECONDARY_SALES = "Pending Secondary Sales"

# Oracle BI keeps polling in the background, so "networkidle" never fires; wait on elements instead.
PAGE_TIMEOUT_MS = 90_000
APPLY_TIMEOUT_S = 300


def screenshot(page: Page, name: str) -> None:
    path = SCREENSHOTS_DIR / f"{datetime.now():%Y%m%d_%H%M%S}_{name}.png"
    page.screenshot(path=str(path), full_page=True)
    log.info("screenshot saved: %s", path)


@contextmanager
def browser_page(headless: bool):
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless)
        context = browser.new_context(viewport={"width": 1440, "height": 900}, accept_downloads=True)
        context.set_default_timeout(PAGE_TIMEOUT_MS)
        page = context.new_page()
        try:
            yield page
        except Exception:
            try:
                screenshot(page, "error")
            except Exception:
                log.warning("could not take error screenshot (browser already closed?)")
            raise
        finally:
            logout(page)
            browser.close()


def logout(page: Page) -> None:
    try:
        sign_out = page.locator("#logout:visible")
        if not sign_out.count():
            log.info("not signed in, nothing to sign out of")
            return
        sign_out.first.click()
        page.locator("#logout").wait_for(state="detached", timeout=30_000)
        page.wait_for_load_state("load", timeout=30_000)
        log.info("signed out of the website (%s)", page.url.split("?")[0])
    except Exception as e:
        log.warning("sign out failed: %s", e)


def login(page: Page, config: Config) -> None:
    log.info("opening login page")
    page.goto(config.site_url, wait_until="load")
    if "blocked" in page.title().lower():
        raise RuntimeError("site firewall blocked the browser (try HEADLESS=false)")
    page.fill("#username", config.username)
    page.fill("#password", config.password)
    page.click("#submitid")
    page.locator("#dashboard").wait_for(state="visible")
    log.info("logged in")


def open_report(page: Page, report_name: str) -> None:
    log.info("opening report: %s", report_name)
    page.goto(STOCKIST_DASHBOARD_URL, wait_until="load")
    page.get_by_text(REPORT_SECTION_TAB, exact=True).first.click()
    page.wait_for_load_state("load")
    page.get_by_text(report_name, exact=True).first.click()
    page.wait_for_load_state("load")
    # Oracle BI keeps hidden copies of other pages' prompts in the DOM, so match visible ones only.
    page.locator("input.promptEditBoxField:visible").first.wait_for()
    page.locator("#gobtn:visible").first.wait_for()
    log.info("report page ready: %s", report_name)


def set_date_range(page: Page, from_str: str, to_str: str) -> None:
    boxes = page.locator("input.promptEditBoxField:visible")
    for index, value in ((0, from_str), (1, to_str)):
        box = boxes.nth(index)
        box.click()
        box.fill(value)
        box.press("Tab")
    actual = (boxes.nth(0).input_value(), boxes.nth(1).input_value())
    if actual != (from_str, to_str):
        raise RuntimeError(f"date boxes show {actual}, expected {(from_str, to_str)}")
    log.info("date range set: %s to %s", from_str, to_str)


def _time_run_text(page: Page) -> str | None:
    try:
        loc = page.get_by_text("Time run:").locator("visible=true").first
        return loc.inner_text(timeout=1000) if loc.count() else None
    except Exception:
        return None


# Finds a visible "No Results" label and checks that its panel lists our dates
# ("Date is between <from> and <to>"), so a stale panel from another filter doesn't count.
_NO_RESULTS_JS = """
([fromStr, toStr]) => {
  const visible = el => { const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; };
  const labels = [...document.querySelectorAll('body *')].filter(el =>
    el.childElementCount === 0 && el.textContent.trim() === 'No Results' && visible(el));
  for (const label of labels) {
    let el = label;
    for (let depth = 0; depth < 8 && el && el !== document.body; depth++, el = el.parentElement) {
      const text = el.innerText || '';
      if (text.includes(fromStr) && text.includes(toStr)) return true;
    }
  }
  return false;
}
"""


def _no_results_for(page: Page, from_str: str, to_str: str) -> bool:
    try:
        return bool(page.evaluate(_NO_RESULTS_JS, [from_str, to_str]))
    except Exception:
        return False


def apply_filters(page: Page, from_str: str, to_str: str) -> bool:
    """Click Apply and wait for the result; returns False when the site shows "No Results" for our dates."""
    before = _time_run_text(page)
    page.locator("#gobtn:visible").first.click()
    # The report header's "Time run: ..." timestamp changes once the filtered results are in.
    # The site can sit on "Searching..." for minutes, so wait longer than normal page loads.
    for second in range(1, APPLY_TIMEOUT_S + 1):
        page.wait_for_timeout(1000)
        now = _time_run_text(page)
        if now and now != before:
            log.info("filters applied (%s)", now.strip())
            return True
        if _no_results_for(page, from_str, to_str):
            log.info("no results for %s to %s", from_str, to_str)
            return False
        if second % 30 == 0:
            log.info("still waiting for the site to load the report (%d s)...", second)
    raise RuntimeError(
        f"the website did not finish loading the report within {APPLY_TIMEOUT_S // 60} minutes "
        "(stuck on 'Searching...'). Please try again later."
    )


def export_excel(page: Page, dest: Path) -> Path:
    export_link = page.locator('a[name="ReportLinkMenu"]:visible', has_text="Export").first
    export_link.scroll_into_view_if_needed()
    export_link.click()
    excel = page.get_by_text("Excel", exact=True).locator("visible=true").first
    excel.wait_for()
    excel.hover()
    # Some Oracle BI versions open an "Excel 2007+" sub-menu; others download straight from "Excel".
    sub = page.get_by_text("Excel 2007+", exact=True).locator("visible=true")
    page.wait_for_timeout(1000)
    target = sub.first if sub.count() else excel
    with page.expect_download(timeout=180_000) as dl_info:
        target.click()
    download = dl_info.value
    suffix = Path(download.suggested_filename).suffix or ".xlsx"
    path = dest.with_suffix(suffix)
    download.save_as(path)
    log.info("downloaded: %s", path)
    return path


def download_reports(
    config: Config, headless: bool, from_str: str, to_str: str, dest_dir: Path
) -> tuple[dict[str, Path], list[str]]:
    """Export both reports; returns the downloaded files and the names of reports that had no results."""
    dest_dir.mkdir(parents=True, exist_ok=True)
    files: dict[str, Path] = {}
    empty_reports: list[str] = []
    with browser_page(headless) as page:
        login(page, config)
        for name in (SECONDARY_SALES_DETAIL, PENDING_SECONDARY_SALES):
            slug = name.lower().replace(" ", "_")
            open_report(page, name)
            set_date_range(page, from_str, to_str)
            if not apply_filters(page, from_str, to_str):
                screenshot(page, f"{slug}_no_results")
                log.info("%s: no data for this period, skipping export", name)
                empty_reports.append(name)
                continue
            screenshot(page, f"{slug}_filtered")
            files[name] = export_excel(page, dest_dir / slug)
    return files, empty_reports
