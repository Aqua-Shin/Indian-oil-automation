import logging
import os
import re
from collections import Counter
from copy import copy
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter, range_boundaries

from config import MASTERS_DIR

log = logging.getLogger("master")

MASTER_TEMPLATE = MASTERS_DIR / "1.1, Master Data.xlsx"
BLOCK_TITLE = "LIFTING"
MASTER_GROUP_COLUMNS = ("Bazaar", "Dealer", "Fleet", "OEM", "Xpert")
TOTAL_COLUMN = "Total"
# Site "Customer Group" value (upper-cased) -> master column header.
GROUP_TO_COLUMN = {
    "BAZAAR": "Bazaar",
    "DEALER": "Dealer",
    "FLEET": "Fleet",
    "OEM": "OEM",
    "SERVOXPERT": "Xpert",
}
# When a name appears on several master rows, route each group to the row with this Category (col C).
GROUP_TO_CATEGORY = {
    "BAZAAR": "Bazaar",
    "OEM": "OE",
    "FLEET": "Fleet",
    "DEALER": "RO",
    "SERVOXPERT": "Bazaar",
}
# New rows only: website SSF Name -> how the master writes it (others are written as given).
SSF_NAME_DISPLAY = {
    "LENKA,SARAT CHANDRA": "S. C. Lenka",
    "BARAL,DAMBURUDHAR": "Dambrudhar Baral",
    "SAHOO,SWADHIN KUMAR": "Swadhin Sahoo",
    "TRIPHATY,SIBARAMAN": "S. R. Tripathy",
}
# New rows only: website Customer Group -> master Customer Category (others are left blank).
GROUP_TO_NEW_ROW_CATEGORY = {
    "BAZAAR": "Bazaar",
    "SERVOXPERT": "Bazaar",
    "DEALER": "RO",
    "OEM": "OE",
}
NAME_COL = 1
SSF_COL = 2
CATEGORY_COL = 3
TOTAL_ROW_LABELS = {"TOTAL", "GRAND TOTAL"}
HEADER_SEARCH_ROWS = 10


def _norm(text) -> str:
    return " ".join(str(text).upper().split())


def _ssf_display(ssf: str) -> str | None:
    if not ssf:
        return None
    key = re.sub(r"\s*,\s*", ",", _norm(ssf))
    return SSF_NAME_DISPLAY.get(key, ssf)


def _category_for(group: str) -> str | None:
    return GROUP_TO_NEW_ROW_CATEGORY.get(_norm(group)) if group else None


def output_path(data_through: date) -> Path:
    return MASTERS_DIR / f"Master Data {data_through:%d-%m-%Y}.xlsx"


def find_header(ws, file_name: str) -> tuple[int, dict[str, int]]:
    """Locate the LIFTING block: returns its header row and the column of each group/Total header."""
    wanted = {_norm(h): h for h in (*MASTER_GROUP_COLUMNS, TOTAL_COLUMN)}
    for r in range(1, HEADER_SEARCH_ROWS + 1):
        for c in range(1, ws.max_column + 1):
            if _norm(ws.cell(r, c).value or "") != BLOCK_TITLE:
                continue
            header_row = r + 1
            found: dict[str, int] = {}
            # Other blocks (target, SHORTFALL) reuse the same headers, so take the first match from LIFTING on.
            for col in range(c, ws.max_column + 1):
                key = _norm(ws.cell(header_row, col).value or "")
                if key in wanted and wanted[key] not in found:
                    found[wanted[key]] = col
            if len(found) == len(wanted):
                return header_row, found
    raise ValueError(
        f"{file_name}: no '{BLOCK_TITLE}' block with headers {list(wanted.values())} "
        f"in the first {HEADER_SEARCH_ROWS} rows"
    )


def _is_formula(value) -> bool:
    return isinstance(value, str) and value.startswith("=")


def _new_row(ws, style_row: int, formula_row: int | None, dst_row: int, max_col: int, skip_cols: set[int]) -> None:
    """Format dst_row like style_row (never bold, name left-aligned) and copy formula_row's formulas into it."""
    for c in range(1, max_col + 1):
        src, dst = ws.cell(style_row, c), ws.cell(dst_row, c)
        font = copy(src.font)
        font.b = False
        alignment = copy(src.alignment)
        if c == NAME_COL:
            alignment.horizontal = "left"
        dst.font, dst.alignment = font, alignment
        dst.border, dst.fill, dst.protection = copy(src.border), copy(src.fill), copy(src.protection)
        dst.number_format = src.number_format
        dst.value = None
        if formula_row is None or c in skip_cols:
            continue
        f = ws.cell(formula_row, c)
        if _is_formula(f.value):
            dst.value = Translator(f.value, origin=f.coordinate).translate_formula(dst.coordinate)


def _shift_rows_down(ws, start_row: int, count: int, max_col: int) -> None:
    """Move everything from start_row down by count rows (e.g. the TOTAL row), keeping merges and heights."""
    last = ws.max_row
    merges = [m for m in ws.merged_cells.ranges if m.min_row >= start_row]
    for m in merges:
        ws.unmerge_cells(str(m))
    heights = {r: ws.row_dimensions[r].height for r in range(start_row, last + 1)}
    ws.move_range(f"A{start_row}:{get_column_letter(max_col)}{last}", rows=count, translate=False)
    for r in range(start_row, start_row + count):
        ws.row_dimensions[r].height = None
    for r, h in heights.items():
        ws.row_dimensions[r + count].height = h
    for m in merges:
        ws.merge_cells(start_row=m.min_row + count, start_column=m.min_col,
                       end_row=m.max_row + count, end_column=m.max_col)


def _extend_range_end(formula: str, old_end: int, new_end: int) -> str:
    """Point references to the old last data row (e.g. E419 in SUBTOTAL(9,E3:E419)) at the new last row."""
    return re.sub(rf"(\$?[A-Z]{{1,3}}\$?){old_end}(?!\d)", rf"\g<1>{new_end}", formula)


def _has_header(ws, col: int, text: str, header_row: int) -> bool:
    return any(_norm(ws.cell(r, col).value or "") == _norm(text) for r in range(1, header_row + 1))


def write_master(
    pivot: pd.DataFrame,
    data_through: date,
    template: Path,
    customer_info: dict[str, tuple[str, str]] | None = None,
) -> Path:
    """customer_info: Customer Id -> (SSF Name, Customer Group) from the website, used to fill new rows."""
    customer_info = customer_info or {}
    if not template.exists():
        raise FileNotFoundError(f"master template not found: {template}")

    log.info("filling master template: %s", template.name)
    wb = load_workbook(template)
    ws = wb.worksheets[0]
    header_row, col_of = find_header(ws, template.name)
    group_cols = [col_of[g] for g in MASTER_GROUP_COLUMNS]
    total_col = col_of[TOTAL_COLUMN]
    lifting_cols = {*group_cols, total_col}
    max_col = max(ws.max_column, total_col)

    rows_of: dict[str, list[tuple[int, str]]] = {}
    name_rows: list[int] = []
    total_row = None
    for r in range(header_row + 1, ws.max_row + 1):
        name = ws.cell(r, NAME_COL).value
        if name is None or not str(name).strip():
            continue
        if _norm(name) in TOTAL_ROW_LABELS:
            total_row = r
            break
        name_rows.append(r)
        rows_of.setdefault(_norm(name), []).append((r, _norm(ws.cell(r, CATEGORY_COL).value or "")))
    last_row = name_rows[-1] if name_rows else header_row
    formula_row = next(
        (r for r in reversed(name_rows)
         if any(_is_formula(ws.cell(r, c).value) for c in range(1, max_col + 1) if c not in lifting_cols)),
        None,
    )

    data = pivot.drop(columns="Grand Total", errors="ignore").drop(index="Grand Total", level=0, errors="ignore")
    unknown = [g for g in data.columns if _norm(g) not in GROUP_TO_COLUMN]
    if unknown:
        log.warning("customer groups with no master column, NOT written: %s (quantity %s)",
                    unknown, data[unknown].to_numpy().sum())

    def reset_lifting(r: int) -> None:
        for col in group_cols:
            ws.cell(r, col).value = 0
        ws.cell(r, total_col).value = (
            f"=SUM({get_column_letter(min(group_cols))}{r}:{get_column_letter(max(group_cols))}{r})"
        )

    for r in name_rows:
        reset_lifting(r)

    # Different outlets can share a name; when a name has several Ids, each Id gets its own "NAME (Id)" row.
    def add_qty(r: int, group, qty) -> None:
        cell = ws.cell(r, col_of[GROUP_TO_COLUMN[_norm(group)]])
        cell.value = (cell.value or 0) + float(qty)

    def groups_with_qty(values: pd.Series):
        return [(g, q) for g, q in values.items() if _norm(g) in GROUP_TO_COLUMN and q]

    ids_per_name = Counter(_norm(name) for name, _ in data.index)
    split, routed = [], []
    # label -> (customer id, [(group, qty)]), written after making room above TOTAL
    new_rows: dict[str, tuple[str, list]] = {}
    for (name, customer_id), values in data.iterrows():
        shared_name = ids_per_name[_norm(name)] > 1
        id_label = f"{name} ({customer_id})"
        targets = rows_of.get(_norm(id_label)) or (None if shared_name else rows_of.get(_norm(name)))
        if shared_name:
            split.append(id_label)
        if not targets:
            entry = new_rows.setdefault(id_label if shared_name else name, (customer_id, []))
            entry[1].extend(groups_with_qty(values))
            continue
        if len(targets) > 1:
            routed.append(str(name))
        for group, qty in groups_with_qty(values):
            category = _norm(GROUP_TO_CATEGORY.get(_norm(group), ""))
            add_qty(next((row for row, cat in targets if cat == category), targets[0][0]), group, qty)

    if new_rows:
        count = len(new_rows)
        first_new = total_row if total_row else last_row + 1
        if total_row:
            _shift_rows_down(ws, total_row, count, max_col)
            # TOTAL row formulas like SUBTOTAL(9,E3:E419) must now reach the last new row.
            for r in range(total_row + count, ws.max_row + 1):
                for c in range(1, max_col + 1):
                    cell = ws.cell(r, c)
                    if _is_formula(cell.value):
                        cell.value = _extend_range_end(cell.value, last_row, first_new + count - 1)
        write_ssf = _has_header(ws, SSF_COL, "SSF Name", header_row)
        write_category = _has_header(ws, CATEGORY_COL, "Customer Category", header_row)
        if not (write_ssf and write_category):
            log.warning("master has no 'SSF Name' (col B) / 'Customer Category' (col C) header; "
                        "those columns are left blank in new rows")
        for i, (label, (customer_id, groups)) in enumerate(new_rows.items()):
            r = first_new + i
            if name_rows:
                _new_row(ws, name_rows[-1], formula_row, r, max_col, skip_cols={NAME_COL, *lifting_cols})
                ws.row_dimensions[r].height = ws.row_dimensions[name_rows[-1]].height
            ws.cell(r, NAME_COL).value = label
            ssf, group = customer_info.get(customer_id, ("", ""))
            if write_ssf:
                ws.cell(r, SSF_COL).value = _ssf_display(ssf)
            if write_category:
                ws.cell(r, CATEGORY_COL).value = _category_for(group)
            reset_lifting(r)
            for group_name, qty in groups:
                add_qty(r, group_name, qty)

        if ws.auto_filter.ref:
            min_col, min_row, max_col_f, max_row_f = range_boundaries(ws.auto_filter.ref)
            if max_row_f >= last_row:
                ws.auto_filter.ref = (
                    f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col_f)}{max_row_f + count}"
                )
    added = list(new_rows)

    out = output_path(data_through)
    tmp = out.with_name(f"~tmp_{out.name}")
    wb.save(tmp)
    try:
        os.replace(tmp, out)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise PermissionError(f"cannot write {out.name}: close it in Excel and run again")

    log.info("master written: %s (%d customers from reports, %d new rows added)", out, len(data), len(added))
    if split:
        log.info("names shared by several customer Ids, kept as separate rows: %s", ", ".join(split))
    if routed:
        log.info("names on several master rows, split by Customer Category: %s", ", ".join(sorted(set(routed))))
    if added:
        log.info("new customers added at the bottom: %s", ", ".join(added))
    return out
