"""Read the daily reports and add them to the master workbook."""
import hashlib
import logging
import os
import re
import shutil
import tempfile
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

import config
import history

log = logging.getLogger("pipeline")
EXCEL_TYPES = {".xlsx", ".xlsm", ".xls"}


# ---------------------------------------------------------------- one report
def read_report(source):
    """The headings and rows of a report, from a file or from memory."""
    book = load_workbook(source, read_only=True)
    try:
        rows = book.active.iter_rows(values_only=True)
        headers = next(rows, None)
        if not headers or all(h is None for h in headers):
            raise ValueError("The file has no heading row")
        if len(set(headers)) != len(headers):
            raise ValueError("The file has two columns with the same name")
        return tuple(headers), [list(r) for r in rows if any(v is not None for v in r)]
    finally:
        book.close()


def data_hash(headers, rows):
    """A fingerprint of the data itself. A copy saved again in Excel keeps it; one changed number does not."""
    return hashlib.sha256(repr((headers, rows)).encode("utf-8")).hexdigest()


def read_day(value):
    """A real Excel date, or text that starts like 2026-06-01."""
    if isinstance(value, datetime):
        return value
    try:
        return datetime.strptime(str(value).strip()[:10], "%Y-%m-%d")
    except ValueError:
        return None


def name_by_date(headers, rows):
    """The date inside the report as a file name: 01-06-2026, or 01-06-2026 to 03-06-2026. None if there is no date."""
    if config.DATE_COLUMN not in headers:
        return None
    column = headers.index(config.DATE_COLUMN)
    days = {read_day(row[column]) for row in rows} - {None}
    if not days:
        return None
    first, last = f"{min(days):%d-%m-%Y}", f"{max(days):%d-%m-%Y}"
    return first if first == last else f"{first} to {last}"


def free_path(name, extension):
    """A second, different report for the same date gets _01, _02 and so on."""
    path, n = config.RECEIVED_DIR / f"{name}{extension}", 1
    while path.exists():
        path, n = config.RECEIVED_DIR / f"{name}_{n:02d}{extension}", n + 1
    return path


def to_number(value):
    """Text such as '12.5' becomes a number. Anything else, such as NULL, stays as it is."""
    if not isinstance(value, str) or not re.fullmatch(r"-?(\d+\.?\d*|\.\d+)", value.strip()):
        return value
    number = float(value)
    return int(number) if number.is_integer() else number


# ---------------------------------------------------------------- the master
def master_sheet(book):
    """By name, because someone may have added a pivot table on a sheet of its own."""
    return book[config.MASTER_SHEET] if config.MASTER_SHEET in book.sheetnames else book.active


def names_in_master():
    if not config.MASTER_FILE.exists():
        return set()
    book = load_workbook(config.MASTER_FILE, read_only=True)
    try:
        return {row[0] for row in master_sheet(book).iter_rows(min_row=2, max_col=1, values_only=True) if row}
    finally:
        book.close()


def find_copy(fingerprint):
    """The report in the master with exactly this data, or None. Reports taken out of the master do not count."""
    names = history.names_with_data(fingerprint)
    return min(names & names_in_master(), default=None) if names else None


def append_to_master(name, headers, rows):
    expected = (config.SOURCE_COLUMN, *headers)
    if config.MASTER_FILE.exists():
        book = load_workbook(config.MASTER_FILE)
        sheet = master_sheet(book)
        found = tuple(cell.value for cell in sheet[1])
        if found != expected:
            raise ValueError(f"The columns differ from the master: {sorted(set(found) ^ set(expected), key=str) or 'other order'}")
    else:
        book = Workbook()
        sheet = book.active
        sheet.title = config.MASTER_SHEET
        sheet.append(expected)
    if sheet.max_row + len(rows) > config.MAX_ROWS:
        # openpyxl would write the extra rows without a word, and Excel could not open the file any more
        raise ValueError("The master is full. Start a new master workbook.")
    for row in rows:
        sheet.append([name, *(to_number(v) if h in config.NUMBER_COLUMNS else v for h, v in zip(headers, row))])

    # Written next to the master first, so that a failed save never damages it
    config.MASTER_FILE.parent.mkdir(parents=True, exist_ok=True)
    handle, temp = tempfile.mkstemp(suffix=".xlsx", dir=config.MASTER_FILE.parent)
    os.close(handle)
    try:
        book.save(temp)
        os.replace(temp, config.MASTER_FILE)
    finally:
        Path(temp).unlink(missing_ok=True)


# ---------------------------------------------------------------- the folder
def import_file(path):
    if history.file_done(path):
        return
    file_hash = hashlib.sha256(path.read_bytes()).hexdigest()
    if history.file_done(path, file_hash):
        return
    if path.suffix.lower() == ".xls":
        history.record_file(path, file_hash, "not_supported", "Old .xls format. Save it as .xlsx to import it.")
        log.warning("Not imported, save it as .xlsx first: %s", path.name)
        return
    try:
        headers, rows = read_report(path)
        fingerprint = data_hash(headers, rows)
        copy_of = find_copy(fingerprint)
        if copy_of:
            history.record_file(path, file_hash, "exact_copy", f"Same data as {copy_of}")
            log.info("Not added, exact copy of %s: %s", copy_of, path.name)
            return
        name = name_by_date(headers, rows)
        if name is None and not re.match(r"\d\d-\d\d-\d{4}(?!\d)", path.name):
            raise ValueError(f"No date found in the {config.DATE_COLUMN} column")
        if name and not re.fullmatch(re.escape(name) + r"(_\d{2,})?", path.stem):
            old, path = path.name, path.rename(free_path(name, path.suffix.lower()))
            log.info("Renamed by the date inside it: %s is now %s", old, path.name)
        append_to_master(path.name, headers, rows)
        history.record_file(path, file_hash, "completed", f"Rows added: {len(rows)}", fingerprint)
        log.info("Rows added: %s from %s", len(rows), path.name)
    except Exception as error:  # Often the master is open in Excel, or the file is still being copied
        history.record_file(path, file_hash, "needs_review", str(error))
        log.warning("Not imported, will try again: %s | %s", path.name, error)


def import_folder():
    """Import every new file. Oldest first, because the newest copy of a report wins in the cleaning."""
    config.RECEIVED_DIR.mkdir(parents=True, exist_ok=True)
    files = [p for p in config.RECEIVED_DIR.iterdir() if p.is_file() and p.suffix.lower() in EXCEL_TYPES and not p.name.startswith("~$")]
    for path in sorted(files, key=lambda p: (p.stat().st_mtime_ns, p.name)):
        try:
            import_file(path)
        except Exception:
            log.exception("Unable to read the file: %s", path.name)


def copy_for_dashboard():
    """Copy the master for the cleaning step, if it has changed. Returns True when there is new data to clean."""
    if not config.MASTER_FILE.exists():
        return False
    changed = int(config.MASTER_FILE.stat().st_mtime)
    if not config.DASHBOARD_FILE.exists() or int(config.DASHBOARD_FILE.stat().st_mtime) != changed:
        config.DASHBOARD_FILE.parent.mkdir(parents=True, exist_ok=True)
        temp = config.DASHBOARD_FILE.with_suffix(".tmp")
        shutil.copy2(config.MASTER_FILE, temp)
        os.replace(temp, config.DASHBOARD_FILE)
        log.info("Dashboard data updated")
    return not config.CLEAN_FILE.exists() or int(config.CLEAN_FILE.stat().st_mtime) != changed
