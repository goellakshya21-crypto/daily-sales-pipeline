"""Make two weeks of invented daily sales reports in sample_reports/.

Everything here is made up: the company, the places, the people and the numbers.
The reports are messy on purpose, in the ways real exported reports often are:
figures stored as text, 1900 dates for "no visit", values repeated on every row,
names typed in different styles, test entries and a report that is sent twice.

The seed is fixed, so everyone who runs this gets the same figures.
"""
import random
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook

FOLDER = Path(__file__).resolve().parent / "sample_reports"
FIRST_DAY, DAYS, SEED = datetime(2026, 6, 4), 14, 7
SENT_TWICE, CORRECTED = 5, 9  # Report 5 is forwarded again, report 9 gets a correction
NO_VISIT = "1900-01-01 00:00:00"

COLUMNS = [
    "Report_Date", "Unit", "Sales_Manager", "Area_Manager", "Team_Leader", "Location_Code", "Location_Name",
    "Presales_Reps", "Presales_Reps_In", "Vans", "Vans_In", "Route_Code", "Route_Name", "Route_Type",
    "Total_Outlets", "Planned_Outlets", "Unplanned_Outlets", "Plan_Done_%", "Mapped_Outlets", "Mapped_%",
    "Visits", "Planned_Visits", "Unplanned_Visits", "Sales_Calls", "Cases_Per_Sale", "First_Visit", "Last_Visit",
    "Minutes", "Order_Cases", "Invoice_Cases", "Counter_Cases", "Retailer_Cases", "Wholesale_Cases",
]

# name, locations, share of presales routes, share of routes that start, visits with a sale, cases per sale, real daily plan
UNITS = [
    ("North Coast", 13, 0.75, 0.86, 0.88, 5.0, True),
    ("River Valley", 12, 0.35, 0.74, 0.91, 6.5, True),
    ("Lakeside", 10, 0.20, 0.68, 0.84, 7.5, False),
    ("Harbour City", 9, 0.60, 0.90, 0.72, 4.2, True),
    ("Green Plains", 9, 0.10, 0.58, 0.93, 9.0, False),
    ("Hill Country", 7, 0.15, 0.49, 0.89, 8.0, True),
    ("Old Town", 6, 0.80, 0.93, 0.61, 3.4, True),
    ("Sunset Bay", 6, 0.40, 0.71, 0.86, 5.5, False),
    ("Pine Ridge", 4, 0.05, 0.42, 0.95, 11.0, False),
    ("West Market", 4, 0.70, 0.80, 0.78, 4.6, True),
]
FIRST = "Ada Ben Cleo Dario Elin Farid Greta Hugo Iris Jonas Kira Leo Mona Nils Olga Pablo Quinn Rosa Sami Tessa Umar Vera Wim Yara Zeno".split()
LAST = "Alder Birch Cobb Dune Ember Frost Grove Heath Ivory Juniper Knoll Larch Moss North Orchard Pike Quarry Reed Stone Thorn Vale Wolfe".split()
STREETS = "Mill Station Garden Bridge Church Market Forest Harbour School Castle Canal Park".split()


def build_network(rng):
    """The locations and routes, which stay the same on every day."""
    names = [f"{a} {b}" for a in FIRST for b in LAST]
    rng.shuffle(names)
    managers = [names.pop() for _ in range(3)]
    places, code = [], 1000
    for i, (unit, count, presales, start, strike, size, daily_plan) in enumerate(UNITS):
        areas = [names.pop() for _ in range(2 if count > 5 else 1)]
        teams = [(area, names.pop()) for area in areas for _ in range(2 if count > 5 else 1)]
        for n in range(count):
            code += 1
            area, leader = teams[n % len(teams)]
            place = dict(unit=unit, manager=managers[i % 3], area=area, leader=leader, code=f"L{code}", name=f"{rng.choice(STREETS)} Depot {code - 1000}",
                         start=start, strike=strike, size=size, daily_plan=daily_plan, counter=rng.choice([0, 0, 40, 90, 160]), routes=[])
            for k in range(rng.randint(2, 6)):
                kind = "Presales" if rng.random() < presales else "Vansales"
                place["routes"].append(dict(code=f"R{code}{k + 1:02d}", kind=kind, outlets=rng.randint(60, 320), pull=rng.lognormvariate(0, 0.55),
                                            name=names.pop() if kind == "Presales" else f"{rng.choice(STREETS)} Road {rng.randint(1, 40)}"))
            places.append(place)
    for n in range(3):  # Locations that only sell over the counter
        places.append(dict(places[n * 9], code=f"L{code + 1 + n}", name=f"Counter Shop {n + 1}", counter=120, routes=[]))
    places.append(dict(places[0], code="TEST-A", name="Dummy Depot", counter=0, start=1, routes=[dict(code="TEST-A1", kind="Vansales", outlets=5, pull=1, name="Test route")]))
    return places


def route_day(rng, day, place, route):
    """One route on one day."""
    quiet = 0.45 if day.weekday() == 6 else 1.0
    outlets, presales = route["outlets"], route["kind"] == "Presales"
    r = dict.fromkeys(("Total_Outlets", "Planned_Outlets", "Unplanned_Outlets", "Mapped_Outlets", "Visits", "Planned_Visits", "Unplanned_Visits", "Sales_Calls", "Minutes"), 0)
    r.update(Order=0.0, Invoice=0.0, Retail=0.0, Whole=0.0, First_Visit=NO_VISIT, Last_Visit=NO_VISIT)
    if rng.random() > place["start"] * quiet:
        return r
    visits = max(1, round(rng.gauss(24 if presales else 16, 8)))
    planned = round(outlets * rng.uniform(0.18, 0.28)) if place["daily_plan"] else round(outlets * 0.97)
    on_plan = min(planned, round(visits * rng.uniform(0.75, 1)))
    strike = place["strike"] * (0.08 if rng.random() < 0.06 else 1)  # Some days go badly
    calls = sum(rng.random() < strike for _ in range(visits))
    cases = round(sum(rng.lognormvariate(0, 0.6) for _ in range(calls)) * place["size"] * route["pull"] * (0.8 if presales else 1.1), 2)
    odd = rng.random()
    if odd < 0.004:  # One very large order
        calls, cases = rng.randint(1, min(4, visits)), round(rng.uniform(260, 600), 2)
    elif odd < 0.008:  # Cases, but nobody recorded the sales call
        calls = 0
    if presales:
        first, minutes = day + timedelta(hours=8, minutes=rng.randint(20, 170)), sum(rng.randint(6, 19) for _ in range(visits))
    else:  # Van teams often enter their visits late, and some of them all at once
        first = day + timedelta(hours=9, minutes=rng.randint(0, 540))
        minutes = rng.randint(1, max(1, visits - 1)) if rng.random() < 0.22 else sum(rng.randint(4, 16) for _ in range(visits))
    if rng.random() < 0.004:
        first = day + timedelta(hours=23, minutes=40)
    retail = round(cases * rng.uniform(0.7, 1), 2)
    r.update(Total_Outlets=outlets, Planned_Outlets=planned, Unplanned_Outlets=outlets - planned, Mapped_Outlets=round(outlets * rng.uniform(0.7, 1)),
             Visits=visits, Planned_Visits=on_plan, Unplanned_Visits=visits - on_plan, Sales_Calls=calls, Minutes=minutes if visits > 1 else 0, Retail=retail,
             Whole=round((cases - retail) * rng.choice([0, 0, 0.5]), 2), First_Visit=str(first), Last_Visit=str(first + timedelta(minutes=minutes if visits > 1 else 0)))
    r["Order" if presales else "Invoice"] = cases
    return r


def messy(rng, role, name):
    """The same person, typed the way different people type it."""
    if rng.random() < 0.02:
        return rng.choice(["'", "BLANK"])
    if rng.random() < 0.01:
        name = name.replace("O", "0").replace("o", "0", 1)
    return rng.choice([f"{role} - {name}"] * 6 + [f"{role}-{name}", f"{role.lower()} - {name}", f"{role} -  {name}"])


def make_report(rng, day, places):
    rows = []
    for place in places:
        leader, area, manager = messy(rng, "STL", place["leader"]), messy(rng, "ASM", place["area"]), messy(rng, "SM", place["manager"])
        unit = "Harbor City" if place["unit"] == "Harbour City" and rng.random() < 0.1 else place["unit"]
        results = [route_day(rng, day, place, route) for route in place["routes"]]
        count = {k: sum(r["kind"] == k for r in place["routes"]) for k in ("Presales", "Vansales")}
        out = {k: sum(r["kind"] == k and d["Visits"] > 0 for r, d in zip(place["routes"], results)) for k in count}
        signed_in = {k: min(count[k], out[k] + (rng.random() < 0.2)) for k in count}
        counter = round(place["counter"] * rng.uniform(0.6, 1.4), 2)
        for route, d in zip(place["routes"] or [None], results or [route_day(rng, day, dict(place, start=-1), dict(outlets=0, kind=""))]):
            share = lambda a, b: round(100 * a / b, 2) if b else 0
            rows.append([str(day), unit, manager, area, leader, place["code"], place["name"],
                         count["Presales"] if route else "NULL", signed_in["Presales"], count["Vansales"] if route else "NULL", signed_in["Vansales"],
                         route["code"] if route else "NULL", route["name"] if route else "NULL", route["kind"] if route else "NULL",
                         d["Total_Outlets"], d["Planned_Outlets"], d["Unplanned_Outlets"], share(d["Planned_Visits"], d["Planned_Outlets"]),
                         d["Mapped_Outlets"], share(d["Mapped_Outlets"], d["Total_Outlets"]), d["Visits"], d["Planned_Visits"], d["Unplanned_Visits"],
                         d["Sales_Calls"], round((d["Order"] + d["Invoice"]) / d["Sales_Calls"], 2) if d["Sales_Calls"] else 0, d["First_Visit"], d["Last_Visit"],
                         d["Minutes"], d["Order"], d["Invoice"], counter, d["Retail"], d["Whole"]])
    return [[str(v) for v in row] for row in rows]  # The export writes every value as text


def save(path, rows):
    book = Workbook()
    book.active.title = "Report"
    for row in [COLUMNS, *rows]:
        book.active.append(row)
    book.save(path)


def make_all(folder=FOLDER, days=DAYS):
    folder.mkdir(parents=True, exist_ok=True)
    rng = random.Random(SEED)
    places = build_network(rng)
    for n in range(1, days + 1):
        rows = make_report(rng, FIRST_DAY + timedelta(days=n - 1), places)
        save(folder / f"sales report {n:02d}.xlsx", rows)
        if n == SENT_TWICE:
            save(folder / f"sales report {n:02d}_forwarded.xlsx", rows)
        if n == CORRECTED:
            fixed = [list(row) for row in rows]
            column = COLUMNS.index("Counter_Cases")
            for row in fixed:
                if row[5] == fixed[0][5]:
                    row[column] = "500"
            save(folder / f"sales report {n:02d}_corrected.xlsx", fixed)
    return sorted(folder.glob("*.xlsx"))


if __name__ == "__main__":
    print(f"{len(make_all())} invented reports are in {FOLDER.name}/")
