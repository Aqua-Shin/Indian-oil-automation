import logging
import re
from pathlib import Path

import pandas as pd

log = logging.getLogger("transform")

CUSTOMER_ID = "Customer Id"
CUSTOMER_NAME = "Customer Name"
CUSTOMER_GROUP = "Customer Group"
QUANTITY = "Product Quantity(L/Kg)"
SSF_NAME = "SSF Name"
REQUIRED_COLUMNS = (CUSTOMER_ID, CUSTOMER_NAME, CUSTOMER_GROUP, QUANTITY)
BLANK = "(blank)"
HEADER_SEARCH_ROWS = 20


def _key(text) -> str:
    return re.sub(r"\s+", "", str(text)).lower()


def _clean_id(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return BLANK
    # Ids stored as numbers come back as int/float; text Ids keep their leading zeros.
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip() or BLANK


def read_report(path: Path) -> pd.DataFrame:
    raw = pd.read_excel(path, header=None, dtype=object)

    # Exports start with title rows ("Sales Report", "Time run: ..."), so locate the real header row.
    header_row = next(
        (i for i in range(min(HEADER_SEARCH_ROWS, len(raw)))
         if any(_key(v) == _key(CUSTOMER_NAME) for v in raw.iloc[i])),
        None,
    )
    if header_row is None:
        raise ValueError(f"{path.name}: no '{CUSTOMER_NAME}' header row in the first {HEADER_SEARCH_ROWS} rows")

    df = raw.iloc[header_row + 1:].reset_index(drop=True)
    df.columns = [str(c).strip() for c in raw.iloc[header_row]]

    by_key = {_key(c): c for c in df.columns}
    missing = [c for c in REQUIRED_COLUMNS if _key(c) not in by_key]
    if missing:
        raise ValueError(f"{path.name}: missing columns {missing}")
    first_col = df.columns[0]
    is_grand_total = df[first_col].astype(str).str.strip().str.lower() == "grand total"
    keep = {c: by_key[_key(c)] for c in REQUIRED_COLUMNS}
    # SSF Name is only used to fill new master rows, so a report without it still works.
    if _key(SSF_NAME) in by_key:
        keep[SSF_NAME] = by_key[_key(SSF_NAME)]
    df = df.loc[~is_grand_total, list(keep.values())]
    df.columns = list(keep)
    if SSF_NAME not in df.columns:
        df[SSF_NAME] = ""
    df[SSF_NAME] = df[SSF_NAME].where(df[SSF_NAME].notna(), "").astype(str).str.strip()

    for col in (CUSTOMER_NAME, CUSTOMER_GROUP):
        df[col] = df[col].where(df[col].notna(), BLANK).astype(str).str.strip().replace("", BLANK)
    df[CUSTOMER_ID] = df[CUSTOMER_ID].map(_clean_id)
    df[QUANTITY] = pd.to_numeric(df[QUANTITY], errors="coerce")
    bad = int(df[QUANTITY].isna().sum())
    if bad:
        log.warning("%s: %d rows have no numeric quantity, counted as 0", path.name, bad)
        df[QUANTITY] = df[QUANTITY].fillna(0)

    log.info("%s: %d data rows, total quantity %s", path.name, len(df), df[QUANTITY].sum())
    return df


def _empty_pivot() -> pd.DataFrame:
    # Keeps the (name, id) index so master.write_master can treat it like any other pivot.
    return pd.DataFrame(index=pd.MultiIndex.from_tuples([], names=[CUSTOMER_NAME, CUSTOMER_ID]))


def _first_filled(values: pd.Series) -> str:
    return next((v for v in values if v and v != BLANK), "")


def build_pivot(paths: list[Path]) -> tuple[pd.DataFrame, dict[str, tuple[str, str]]]:
    """Returns the pivot and, per Customer Id, (SSF Name, Customer Group) as given by the website."""
    frames = [read_report(p) for p in paths]
    combined = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=list(REQUIRED_COLUMNS))
    if combined.empty:
        log.info("no report data for this period, pivot is empty")
        return _empty_pivot(), {}
    customer_info = {
        cid: (_first_filled(rows[SSF_NAME]), _first_filled(rows[CUSTOMER_GROUP]))
        for cid, rows in combined.groupby(CUSTOMER_ID)
    }
    # Customers are identified by Id (different outlets can share a name); one name per Id.
    combined[CUSTOMER_NAME] = combined.groupby(CUSTOMER_ID)[CUSTOMER_NAME].transform("first")
    # Same layout as an Excel pivot: blanks shown as "(blank)", grand totals on both axes.
    pivot = combined.pivot_table(
        index=[CUSTOMER_NAME, CUSTOMER_ID],
        columns=CUSTOMER_GROUP,
        values=QUANTITY,
        aggfunc="sum",
        fill_value=0,
        margins=True,
        margins_name="Grand Total",
    )
    log.info(
        "pivot built: %d customers x %d customer groups, grand total %s",
        len(pivot) - 1, len(pivot.columns) - 1, pivot.iloc[-1, -1],
    )
    return pivot, customer_info
