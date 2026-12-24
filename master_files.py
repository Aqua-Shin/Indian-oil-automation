import json
import logging
import shutil
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

from config import BASE_DIR, MASTERS_DIR
from master import MASTER_TEMPLATE, find_header

log = logging.getLogger("master_files")

STATE_FILE = BASE_DIR / "app_state.json"


def _month(d: date) -> str:
    return d.strftime("%Y-%m")


def _load_state(today: date) -> dict:
    if STATE_FILE.exists():
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    # First use: assume the template in place belongs to the current month.
    state = {"template_month": _month(today), "prompted_month": _month(today), "backups": {}}
    _save_state(state)
    return state


def _save_state(state: dict) -> None:
    STATE_FILE.write_text(json.dumps(state, indent=2), encoding="utf-8")


def needs_monthly_prompt(today: date) -> bool:
    state = _load_state(today)
    month = _month(today)
    return state["template_month"] != month and state["prompted_month"] != month


def skip_monthly_prompt(today: date) -> None:
    state = _load_state(today)
    state["prompted_month"] = _month(today)
    _save_state(state)


def template_for(data_month_day: date) -> Path:
    """Master template to fill for data of the given month (last month's master on the 1st)."""
    state = _load_state(date.today())
    backup = state["backups"].get(_month(data_month_day))
    if backup and (MASTERS_DIR / backup).exists():
        return MASTERS_DIR / backup
    return MASTER_TEMPLATE


def _backup_name(month: str) -> Path:
    path = MASTERS_DIR / f"{MASTER_TEMPLATE.stem} (backup {month}).xlsx"
    n = 2
    while path.exists():
        path = MASTERS_DIR / f"{MASTER_TEMPLATE.stem} (backup {month}) ({n}).xlsx"
        n += 1
    return path


def install_new_template(new_file: Path, today: date) -> None:
    """Validate the chosen file, back up the current template, and put the new one in its place."""
    find_header(load_workbook(new_file).worksheets[0], new_file.name)

    state = _load_state(today)
    month = _month(today)
    if MASTER_TEMPLATE.exists():
        backup = _backup_name(state["template_month"])
        shutil.copy2(MASTER_TEMPLATE, backup)
        # A replacement within the same month is kept as a file only; the new upload is that month's master.
        if state["template_month"] != month:
            state["backups"][state["template_month"]] = backup.name
        log.info("old master backed up as %s", backup.name)

    shutil.copy2(new_file, MASTER_TEMPLATE)
    state["template_month"] = month
    state["prompted_month"] = month
    _save_state(state)
    log.info("new master installed from %s", new_file)
