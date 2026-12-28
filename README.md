# Contact Center Performance Package

Call records in, answers out. SQL turns 393,132 simulated phone records into daily, weekly and monthly reports, an Excel workbook a supervisor can use without help, and a four page PDF for leadership.

![The first two pages of the December package](docs/img/december.png)

**Open the finished files**

* [Excel workbook](samples/performance_package.xlsx), with pivot tables, slicers, charts and live formulas
* [December 2025 package, PDF](samples/performance_package_december_2025.pdf)
* [User guide, PDF](samples/user_guide.pdf), two pages with practice questions

## What it answers

* **How did we do?** Service level, waits, callers who hung up, handle time, productivity, quality, attendance and forecast error, each against a target.
* **Why were we short of people?** Every month splits the missing hours into causes: the plan, more calls, longer calls, absences, time off schedule and overtime. The causes always add up to the total.
* **What should we change?** In December the plan covered 77% of the hours its own forecast called for. Status checks and password help were 22% of calls, and half of them finished in the phone menu would free about 5 people for the month.

![The Summary sheet in Excel](docs/img/summary.png)

## How it works

The records are laid out the way Amazon Connect stores them. A callback is its own contact that points back to the call that asked for it, times are in UTC, and the export has the usual problems: duplicates, test calls and clocks that disagree.

| Step | File | What it does |
|---|---|---|
| 1 | `sql/01_load.sql` | Reads the exports and the targets |
| 2 | `sql/02_clean.sql` | Keeps one copy of each contact, and sets the rest aside with a reason |
| 3 | `sql/03_calls.sql` | Joins each call to its callback and gives every caller one outcome |
| 4 | `sql/04_forecast.sql` | Builds the forecast that was known three weeks ahead |
| 5 | `sql/05_half_hours.sql` | Calls, waits and people for every half hour |
| 6 | `sql/06_periods.sql` | Days, weeks and months from the same definitions |
| 7 | `sql/07_drivers.sql` | Why the team was short of hours |
| 8 | `sql/08_people.sql` | Scorecards that flag small samples |
| 9 | `sql/09_reasons.sql` | What people call about, and who calls again |
| 10 | `sql/10_checks.sql` | Twelve checks. If one fails, the reports are not built |

The database is [DuckDB](https://duckdb.org). It installs with pip, so there is no server to set up.

## Run it yourself

```
pip install -r requirements.txt
playwright install chromium        # only for the PDFs

python build.py                    # makes the data, builds the database, runs the checks
python report/make_package.py      # writes the Excel workbook
python report/pdf.py 2025-12       # writes the PDF for any month
python tests/check_workbook.py     # needs LibreOffice: changes the pickers and compares every result with SQL
```

## About the data

Call volume, handle time and opening hours follow the public reports of a state health insurance marketplace. Weekly calls land within about 3% of the published charts on average. Everything else is simulated: waits, single calls, people, staffing, quality scores, ratings and attendance. No real caller or employee is in this project, and the targets are examples.

The simulation behind the calls is the same one that runs my [Open Enrollment Planner](https://github.com/tylermaire/open-enrollment-planner), which looks ahead where this package looks back.

This is my own project. It is not a product of that marketplace, and the marketplace did not review it.

Built by [Tyler Maire](https://www.tyleramaire.com).
