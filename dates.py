from datetime import date, timedelta

SITE_DATE_FORMAT = "%d-%m-%Y"


def report_range(today: date) -> tuple[date, date]:
    """1st of the month to yesterday; on the 1st itself, the whole previous month."""
    yesterday = today - timedelta(days=1)
    return yesterday.replace(day=1), yesterday


def to_site_format(d: date) -> str:
    return d.strftime(SITE_DATE_FORMAT)
