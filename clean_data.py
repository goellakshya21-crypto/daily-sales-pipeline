"""Make the cleaned workbook that Power BI reads.

No sales figure is ever changed. Unusual rows are marked, not deleted, and every
correction is counted on the "Change log" sheet of the result.
"""
import os
import re
import shutil
from collections import Counter, defaultdict
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import config
from reports import master_sheet, read_day

BLANK_WORDS = {"", "'", "null", "blank", "none", "n/a", "na", "-"}
UNIT_SPELLINGS = {"Harbor City": "Harbour City"}
LARGE_SALE_CASES, LARGE_SALE_CALLS = 250, 5
PER_LOCATION = ("Presales_Reps", "Presales_Reps_In", "Vans", "Vans_In", "Counter_Cases")
FIGURES = PER_LOCATION + ("Total_Outlets", "Planned_Outlets", "Unplanned_Outlets", "Mapped_Outlets", "Visits", "Planned_Visits", "Unplanned_Visits",
                          "Sales_Calls", "Minutes", "Order_Cases", "Invoice_Cases", "Retailer_Cases", "Wholesale_Cases")
RULES = {  # key: (what was wrong, what was done)
    "repeat": ("Report sent again for the same day", "Kept one row per day, location and route. The newest one wins."),
    "location": ("Counter sales and attendance repeated on every route", "Moved to the Locations sheet, once per location."),
    "no_route": ("Locations without a route", "Kept in the Locations sheet only."),
    "outlets": ("Outlets shown as 0 on routes that did not start", "Changed to blank, because the true number is not in the report."),
    "no_visit": ("1 January 1900 used for 'no visit'", "Changed to blank."),
    "no_name": ("Manager missing, written as ' or BLANK", "Changed to 'Not assigned'."),
    "prefix": ("Role written in different ways, such as 'STL-' and 'stl -'", "Set to one style: 'STL - Name'."),
    "zero": ("Digit 0 typed for the letter O", "Corrected."),
    "spaces": ("Extra spaces in names", "Removed."),
    "unit": ("Unit name misspelled", "Corrected."),
    "same_name": ("One person spelled in two ways in the same unit", "Set to the most common spelling."),
    "test": ("Test entries", "Kept, and marked Yes in Test Entry. The dashboard leaves them out."),
    "next_day": ("Visits dated the day after the report", "Kept, and marked in Check."),
    "bulk": ("Under one minute per visit", "Kept, and marked in Check."),
    "large": (f"{LARGE_SALE_CASES} or more cases from {LARGE_SALE_CALLS} or fewer sales calls", "Kept, and marked in Check."),
    "disagree": ("Cases without a sales call, or the reverse", "Kept, and marked in Check."),
}


class Cleaner:
    """Cleans single values and counts every change."""

    def __init__(self):
        self.changes, self.examples = Counter(), {}

    def note(self, rule, before=None, after=None):
        self.changes[rule] += 1
        if before is not None:
            self.examples.setdefault(rule, f"{before} -> {after}")

    def text(self, value):
        out = re.sub(r"\s+", " ", str(value).replace("\xa0", " ")).strip()
        if out != value:
            self.note("spaces")
        return out

    def person(self, value):
        name = self.text(value)
        if name.lower() in BLANK_WORDS:
            self.note("no_name")
            return "Not assigned"
        fixed = re.sub(r"(?<=[A-Za-z])0|0(?=[A-Za-z]{2})", lambda m: "O" if m.start() == 0 or not name[m.start() - 1].isalpha() else "o", name)
        if fixed != name:
            self.note("zero", name, fixed)
        styled = re.sub(r"^(SM|ASM|STL)\s*-\s*", lambda m: m.group(1).upper() + " - ", fixed, flags=re.I)
        if styled != fixed:
            self.note("prefix", fixed, styled)
        return styled

    def unit(self, value):
        name = self.text(value)
        if name in UNIT_SPELLINGS:
            self.note("unit", name, UNIT_SPELLINGS[name])
        return UNIT_SPELLINGS.get(name, name)

    def moment(self, value):
        when = value if isinstance(value, datetime) else datetime.strptime(str(value)[:19], "%Y-%m-%d %H:%M:%S")
        if when.year == 1900:
            self.note("no_visit")
            return None
        return when


def is_blank(value):
    return value is None or str(value).strip().lower() in BLANK_WORDS


def share(part, whole):
    return round(part / whole, 4) if part is not None and whole else None


def read_rows(source, cleaner):
    """One row per day, location and route. A later copy replaces an earlier one."""
    book = load_workbook(source, read_only=True)
    rows = master_sheet(book).iter_rows(values_only=True)
    header, unique = next(rows), {}
    for values in rows:
        if all(v is None for v in values):
            continue
        r = dict(zip(header, values))
        r["day"] = read_day(r[config.DATE_COLUMN])
        if r["day"] is None:  # Fall back on the date in the file name
            r["day"] = datetime.strptime(r[config.SOURCE_COLUMN][:10], "%d-%m-%Y")
        key = (r["day"], r["Location_Code"], r["Route_Code"])
        if unique.pop(key, None):
            cleaner.note("repeat")
        unique[key] = r
    book.close()
    return list(unique.values())


def clean_row(r, c):
    n = {name: 0 if is_blank(r[name]) else r[name] for name in FIGURES}
    started, cases = n["Visits"] > 0, round(n["Order_Cases"] + n["Invoice_Cases"], 2)
    first, last = c.moment(r["First_Visit"]), c.moment(r["Last_Visit"])
    has_route = not is_blank(r["Route_Code"])
    outlets = [n[k] for k in ("Total_Outlets", "Planned_Outlets", "Unplanned_Outlets", "Mapped_Outlets")]
    if has_route and not started and not any(outlets):
        c.note("outlets")
        outlets = [None] * 4
    codes = {k: c.text(r[k]) for k in ("Location_Code", "Location_Name", "Route_Code", "Route_Name")}
    test = bool(re.search("dummy|test", " ".join(codes.values()), re.I))
    marks = [("test", test, "Test entry"),
             ("next_day", bool(last and last.date() > r["day"].date()), "Visits dated the next day"),
             ("bulk", n["Visits"] > 1 and n["Minutes"] < n["Visits"], "Logged in bulk"),
             ("large", cases >= LARGE_SALE_CASES and n["Sales_Calls"] <= LARGE_SALE_CALLS, "Large sale, few calls"),
             ("disagree", bool(cases) != bool(n["Sales_Calls"]), "Cases and sales calls disagree")]
    for rule, found, _ in marks:
        if found:
            c.note(rule)
    return {
        "Report Date": r["day"], "Unit": c.unit(r["Unit"]), "Sales Manager": c.person(r["Sales_Manager"]), "Area Manager": c.person(r["Area_Manager"]),
        "Team Leader": c.person(r["Team_Leader"]), "Location Code": codes["Location_Code"], "Location Name": codes["Location_Name"],
        "Route Code": codes["Route_Code"], "Route Name": codes["Route_Name"], "Route Type": {"Vansales": "Van sales"}.get(r["Route_Type"], r["Route_Type"]),
        "Started": "Yes" if started else "No", "Total Outlets": outlets[0], "Planned Outlets": outlets[1], "Unplanned Outlets": outlets[2], "Mapped Outlets": outlets[3],
        "Visits": n["Visits"], "Planned Visits": n["Planned_Visits"], "Unplanned Visits": n["Unplanned_Visits"], "Sales Calls": n["Sales_Calls"],
        "First Visit": first, "Last Visit": last, "Minutes First To Last": n["Minutes"] if started else None,
        "Presales Cases": n["Order_Cases"], "Van Cases": n["Invoice_Cases"], "Cases Sold": cases, "Retailer Cases": n["Retailer_Cases"], "Wholesale Cases": n["Wholesale_Cases"],
        "Untagged Cases": max(0, round(cases - n["Retailer_Cases"] - n["Wholesale_Cases"], 2)),
        "Planned Visited %": share(n["Planned_Visits"], outlets[1]), "Visits With Sale %": share(n["Sales_Calls"], n["Visits"]),
        "Cases Per Sale": round(cases / n["Sales_Calls"], 2) if n["Sales_Calls"] else None, "Test Entry": "Yes" if test else "No",
        "Check": "; ".join(label for _, found, label in marks if found) or None, "Source File": r[config.SOURCE_COLUMN], "Date In Report": r["day"],
        "_route": has_route, "_location": tuple(n[k] for k in PER_LOCATION),
    }


def merge_spellings(rows, c):
    """The same letters in the same unit are the same person. Use the most common spelling."""
    for field in ("Sales Manager", "Area Manager", "Team Leader"):
        spellings = defaultdict(Counter)
        for d in rows:
            spellings[(d["Unit"], re.sub(r"[^a-z]", "", d[field].lower()))][d[field]] += 1
        for d in rows:
            options = spellings[(d["Unit"], re.sub(r"[^a-z]", "", d[field].lower()))]
            best = max(options, key=lambda s: (options[s], s))
            if d[field] != best:
                c.note("same_name", d[field], best)
                d[field] = best


def by_location(rows, c):
    """Counter sales and attendance belong to the location, so they get a table of their own."""
    groups = defaultdict(list)
    for d in rows:
        groups[(d["Report Date"], d["Location Code"])].append(d)
    result = []
    for group in groups.values():
        if len({d["_location"] for d in group}) > 1:
            raise ValueError(f"The routes of location {group[0]['Location Code']} disagree about its counter sales or attendance")
        a, active = group[0], sum(d["Started"] == "Yes" for d in group)
        reps, reps_in, vans, vans_in, counter = a["_location"]
        c.changes["location"] += len(group) - 1
        result.append({**{k: a[k] for k in ("Report Date", "Unit", "Sales Manager", "Area Manager", "Team Leader", "Location Code", "Location Name")},
                       "Presales Routes": reps, "PSRs Signed In": reps_in, "Van Routes": vans, "Vans Signed In": vans_in, "Routes With Visits": active,
                       "Route Cases": round(sum(d["Cases Sold"] for d in group), 2), "Counter Sales Cases": counter, "Test Entry": a["Test Entry"]})
    return result


# ---------------------------------------------------------------- write
def add_sheet(book, title, columns, data):
    sheet = book.create_sheet(title)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(data) + 1}"
    formats = [("dd mmm yyyy hh:mm" if "Visit" in n and n.split()[0] in ("First", "Last") else "dd mmm yyyy" if "Date" in n else "0.0%" if n.endswith("%") else None) for n in columns]
    for i, name in enumerate(columns):
        longest = max((len(str(row[i])) for row in data[:500] if row[i] is not None and not isinstance(row[i], datetime)), default=0)
        sheet.column_dimensions[get_column_letter(i + 1)].width = max(12, min(60, longest + 2), 18 if formats[i] and "hh" in formats[i] else 0)
    head = []
    for name in columns:
        cell = WriteOnlyCell(sheet, name)
        cell.font, cell.fill = Font(name="Arial", size=10, bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1E6AE4")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        head.append(cell)
    sheet.append(head)
    for row in data:
        cells = []
        for value, style in zip(row, formats):
            if style and value is not None:
                value = WriteOnlyCell(sheet, value)
                value.number_format = style
            cells.append(value)
        sheet.append(cells)


def refresh_view_copy():
    """Update the file people open. The version that was there is kept in backups/, the newest 10 only."""
    config.VIEW_FILE.parent.mkdir(parents=True, exist_ok=True)
    if config.VIEW_FILE.exists():
        with open(config.VIEW_FILE, "r+b"):  # Stops here if the file is open in Excel
            pass
        config.BACKUP_DIR.mkdir(parents=True, exist_ok=True)
        shutil.copy2(config.VIEW_FILE, config.BACKUP_DIR / f"{datetime.now():%Y-%m-%d_%H%M%S}_clean.xlsx")
    fresh = config.VIEW_FILE.with_suffix(".tmp")
    shutil.copyfile(config.CLEAN_FILE, fresh)
    os.replace(fresh, config.VIEW_FILE)
    for old in sorted(config.BACKUP_DIR.glob("*_clean.xlsx"))[:-config.KEEP_BACKUPS]:
        old.unlink()


def build():
    """Clean the copy of the master and return a short summary."""
    c = Cleaner()
    changed = config.DASHBOARD_FILE.stat().st_mtime
    rows = [clean_row(r, c) for r in read_rows(config.DASHBOARD_FILE, c)]
    if not rows:
        return "the master is empty"
    merge_spellings(rows, c)
    order = lambda d: (d["Report Date"], d["Unit"], d["Location Code"], d.get("Route Code", ""))
    locations, routes = sorted(by_location(rows, c), key=order), sorted((d for d in rows if d["_route"]), key=order)
    c.changes["no_route"] = len(rows) - len(routes)
    columns = [k for k in rows[0] if not k.startswith("_")]
    check = [k for k in ("Report Date", "Check", "Unit", "Team Leader", "Location Name", "Route Name", "Route Type", "Visits", "Sales Calls", "Cases Sold", "First Visit", "Last Visit")]

    book = Workbook(write_only=True)
    add_sheet(book, "Routes", columns, [[d[k] for k in columns] for d in routes])
    add_sheet(book, "Locations", list(locations[0]), [list(d.values()) for d in locations])
    add_sheet(book, "Rows to check", check, [[d[k] for k in check] for d in routes if d["Check"]])
    add_sheet(book, "Change log", ["What was wrong", "What was done", "Number", "Example"], [[*RULES[k], c.changes[k], c.examples.get(k)] for k in RULES if c.changes[k]])
    config.CLEAN_FILE.parent.mkdir(parents=True, exist_ok=True)
    temp = config.CLEAN_FILE.with_suffix(".tmp")
    book.save(temp)
    os.utime(temp, (changed, changed))  # Shows which version of the master this was made from
    os.replace(temp, config.CLEAN_FILE)
    summary = f"{len({d['Report Date'] for d in rows})} days, {len(routes)} route rows, {len(locations)} location rows, {sum(c.changes.values())} corrections and marks"
    try:
        refresh_view_copy()
    except PermissionError:
        summary += f" ({config.VIEW_FILE.name} in {config.VIEW_FILE.parent.name}/ is open, so that copy was not updated)"
    return summary
