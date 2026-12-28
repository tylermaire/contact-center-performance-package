"""Changes the month, day, week and team in the workbook, recalculates it, and compares what it shows with SQL."""
import datetime as dt
import os
import subprocess
import sys
import tempfile
import warnings

import duckdb
import openpyxl

warnings.filterwarnings("ignore")
ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
sys.path.insert(0, os.path.join(ROOT, "report"))
import workbook

con = duckdb.connect(os.path.join(ROOT, "output", "contact_center.duckdb"), read_only=True)
picks = [("November 2025", dt.date(2025, 11, 3), "Week of Nov 2, 2025", "Team 4"), ("December 2025", dt.date(2025, 12, 15), "Week of Dec 14, 2025", "All teams"),
         ("January 2026", dt.date(2026, 1, 10), "Week of Jan 11, 2026", "Team 10"), ("September 2026", dt.date(2026, 9, 30), "Week of Sep 27, 2026", "Team 1")]
bad = 0


def same(label, a, b, tol=1e-6):
    global bad
    a = None if a == "" else a
    ok = (a is None and b is None) or (a is not None and b is not None and abs(float(a) - float(b)) <= tol * max(1, abs(float(b))))
    if not ok:
        bad += 1
        print("  DIFFERENT", label, a, b)


with tempfile.TemporaryDirectory() as tmp:
    base = os.path.join(tmp, "base.xlsx")
    workbook.build(con, base)
    for month, day, week, team in picks:
        wb = openpyxl.load_workbook(base)
        wb["Summary"]["C4"] = month
        wb["Daily"]["C4"] = day
        wb["Weekly"]["C4"] = week
        wb["People"]["C4"] = month
        wb["People"]["H4"] = team
        wb["Reasons"]["C4"] = month
        path = os.path.join(tmp, "pick.xlsx")
        wb.save(path)
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", os.path.join(tmp, "out"), path], check=True, capture_output=True)
        w = openpyxl.load_workbook(os.path.join(tmp, "out", "pick.xlsx"), data_only=True)
        errors = [f"{s.title}!{c.coordinate}" for s in w.worksheets[:12] for r in s.iter_rows() for c in r if isinstance(c.value, str) and c.value.startswith("#")]
        bad += len(errors)
        if errors:
            print("  ERRORS", errors[:10])
        start = dt.datetime.strptime(month, "%B %Y").date()
        cur = con.execute("select p.*, d.* exclude (grain, period_start) from periods p join drivers d using (grain, period_start) where grain = 'Month' and period_start = ?", [start])
        row = dict(zip([d[0] for d in cur.description], cur.fetchone()))
        s = w["Summary"]
        for r, m in zip(range(10, 24), ["calls", "forecast_error", "service_level", "avg_wait_min", "avg_callback_wait_min", "abandon_rate", "handle_min", "occupancy", "calls_per_phone_hour", "adherence", "unplanned_absence", "quality", "satisfaction", "repeat_rate"]):
            same(f"Summary {month} {m}", s[f"C{r}"].value, row[m])
        for r, m in zip(range(28, 34), ["short_in_the_plan", "more_calls", "longer_calls", "more_people_out", "off_schedule", "overtime_worked"]):
            same(f"Summary {month} {m}", s[f"C{r}"].value, row[m])
        same("hours short", s["C34"].value, row["hours_short"], 1e-3)
        d = w["Daily"]
        calls, answered, within, hung = con.execute("select sum(calls), sum(answered), sum(within_5_min), sum(hung_up) from half_hours where work_date = ?", [day]).fetchone()
        same(f"Daily {day} calls", d["C34"].value, calls)
        same(f"Daily {day} answered", d["F34"].value, answered)
        same(f"Daily {day} within", d["G34"].value, within / answered)
        same(f"Daily {day} hung", d["H34"].value, hung)
        same(f"Daily {day} tile", d["C7"].value, calls)
        k = w["Weekly"]
        ws = dt.datetime.strptime(week.replace("Week of ", ""), "%b %d, %Y").date()
        wk = con.execute("select calls, service_level, abandon_rate from periods where grain = 'Week' and period_start = ?", [ws]).fetchone()
        same(f"{week} calls", k["C14"].value, wk[0])
        same(f"{week} days add up", sum(k[f"C{r}"].value or 0 for r in range(7, 14) if k[f"C{r}"].value != ""), wk[0])
        same(f"{week} service", k["F14"].value, wk[1])
        p = w["People"]
        n, handled = con.execute("select count(*), sum(calls_handled) from people_months where month = ? and (? = 'All teams' or team = ?)", [start, team, team]).fetchone()
        shown = [r for r in range(8, 8 + 200) if p[f"B{r}"].value not in (None, "")]
        same(f"People {month} {team}", len(shown), n)
        same(f"People {month} {team} calls", sum(p[f"G{r}"].value for r in shown), handled)
        q = w["Reasons"]
        same(f"Reasons {month}", q["C20"].value, row["calls"])
        c = w["Checks"]
        fails = [c[f"B{r}"].value for r in range(6, 24) if c[f"C{r}"].value == "Fail"]
        bad += len(fails)
        print(f"{month}, {day}, {week}, {team}: {'no differences' if not bad else str(bad) + ' problems'}; headline: {s['B6'].value} {s['B7'].value}")
        print("   reasons:", q["B21"].value)
print("PASS" if not bad else "FAIL")
sys.exit(bool(bad))
