"""Writes the two page user guide. Practice answers are read from the database, so they stay right."""
import base64
import datetime as dt
import os

import duckdb

from pdf import CSS, ROOT, SOURCE, pct

EXTRA = """
.shot { display: block; width: 100%; border: .75pt solid #C9D3DF; margin: 6pt 0 4pt }
h1 { margin-bottom: 4pt }
.steps { counter-reset: s; list-style: none; margin: 4pt 0 0; padding: 0 }
.steps li { counter-increment: s; position: relative; padding-left: 21pt; margin: 0 0 4.5pt }
.steps li::before { content: counter(s); position: absolute; left: 0; top: 1pt; width: 14pt; height: 14pt; border-radius: 50%; background: #1B3A5C; color: #fff; font-size: 8.6pt; font-weight: 700; line-height: 14pt; text-align: center }
code { font: 9.4pt/1.3 Consolas, 'DejaVu Sans Mono', monospace; background: #EEF3F8; padding: 1pt 4pt }
pre { font: 9.4pt/1.5 Consolas, 'DejaVu Sans Mono', monospace; background: #EEF3F8; padding: 7pt 10pt; margin: 6pt 0 }
.when td { vertical-align: top; text-align: left } .when th { text-align: left } .when td:first-child { font-weight: 700; color: #1B3A5C; width: 1.25in }
.tight p { margin-bottom: 5pt } h2 { margin-top: 13pt }
.qa { margin: 0; padding-left: 16pt } .qa li { margin-bottom: 4pt }
"""


def picture(name):
    with open(os.path.join(ROOT, "docs", "img", name), "rb") as f:
        return "data:image/png;base64," + base64.b64encode(f.read()).decode()


def compose(con):
    one = lambda sql, *a: con.execute(sql, list(a)).fetchone()
    half = one("select min(half_hour_min) from half_hours where work_date = '2025-12-09' and answered > 0 and within_5_min / answered < 0.5")[0]
    miss = one("select strftime(period_start, '%B %Y'), forecast_error from periods where grain = 'Month' order by forecast_error desc limit 1")
    hung = one("select sum(calls) from pivot_source where reason = 'Status check' and weekday = 'Monday' and outcome = 'Hung up'")[0]
    now, then = one("select count(*) filter (service_level >= 0.80), count(*) filter (service_level >= 0.75) from periods where grain = 'Month'")
    clock = dt.time(half // 60, half % 60).strftime("%I:%M %p").lstrip("0")
    words = {5: "five", 6: "six", 7: "seven", 8: "eight"}
    foot = lambda p: f'<div class="foot"><span>Simulated data, modeled on the published reports of {SOURCE}. Built by Tyler Maire.</span><span>User guide, page {p} of 2</span></div>'
    p1 = f"""<section class="page tight"><p class="kick">User guide</p><h1>Contact center performance package</h1>
<p class="lead">Use this workbook to see how the phones did, find out why, and decide what to change. You only need Excel.</p>
<h2>Your routine</h2>
<table class="when"><tr><th>When</th><th>Open</th><th>What to look for</th></tr>
<tr><td>Each morning</td><td>Daily</td><td>Find the first half hour that turns red. Compare calls with the forecast, and check how many people were answering.</td></tr>
<tr><td>Each Monday</td><td>Weekly</td><td>Read the Change row. If calls ran over forecast two weeks in a row, tell whoever builds the schedule.</td></tr>
<tr><td>Each month</td><td>Summary, Reasons</td><td>Read the two sentences at the top. Then see which cause added the most hours, and which calls used the most time.</td></tr>
<tr><td>Before coaching</td><td>People</td><td>Pick the team. Check the Note column first, because a few reviews are not enough to judge anyone.</td></tr></table>
<h2>Pick a month and read across</h2><p>Yellow cells are yours to change. Everything else is worked out for you, so please don't type over it.</p>
<img class="shot" src="{picture('summary.png')}" alt="The Summary sheet for December 2025">
<p class="note">On target, Watch and Off target come from the Targets sheet. The line at the end of each row shows every month so far.</p>
<h2>Change a goal</h2><p>Open Targets and type a new number in a yellow cell. Every status and color follows. The numbers in there now are examples, not anyone's official goals.</p>{foot(1)}</section>"""
    p2 = f"""<section class="page tight"><h2>Ask your own question</h2>
<ol class="steps"><li>Open Explore. If you see a yellow bar at the top, choose Enable Editing.</li><li>Click a button in Outcome, Weekday or Month. Hold Ctrl to choose more than one.</li><li>Click the small funnel with an x to clear a filter.</li></ol>
<img class="shot" src="{picture('explore.png')}" alt="The Explore sheet filtered to callers who hung up on Mondays"><p class="note">This view shows people who hung up on Mondays, by reason and month.</p>
<h2>Practice</h2>
<ol class="qa"><li>Pick December 9, 2025 on Daily. In which half hour did fewer than half of answered callers first get through within 5 minutes?</li><li>Which month on Monthly has the largest daily forecast error?</li>
<li>On Explore, how many people calling to check a status hung up on a Monday?</li><li>On Targets, change the 5 minute goal from 80% to 75%. How many months turn green on Monthly?</li></ol>
<p class="note" style="margin-top:5pt"><b>Answers.</b> 1: {clock}. 2: {miss[0]}, at {pct(miss[1], 1)}. 3: {hung:,.0f}. 4: {words[then].capitalize()}, up from {words[now]}.</p>
<div class="two" style="margin-top:12pt"><div><h2>Read it fairly</h2>
<p>A caller who takes a callback is counted once, on the day they first called.</p><p>Average hold leaves callbacks out. They have their own line, and it includes overnight waits.</p><p>Hours short compares the hours callers needed with the hours people were on the phones. Its causes always add up.</p></div>
<div><h2>Load new data</h2><p>Put the new exports in <code>data/raw</code>, then run:</p>
<pre>python build.py
python report/make_package.py
python report/pdf.py 2026-10</pre><p>The build runs 12 checks and stops if one fails, so a broken file is caught before anyone sees a report.</p></div></div>{foot(2)}</section>"""
    return f'<!doctype html><html lang="en"><head><meta charset="utf-8"><title>User guide: contact center performance package</title><style>{CSS}{EXTRA}</style></head><body>{p1}{p2}</body></html>'


if __name__ == "__main__":
    from playwright.sync_api import sync_playwright
    con = duckdb.connect(os.path.join(ROOT, "output", "contact_center.duckdb"), read_only=True)
    out = os.path.join(ROOT, "output", "user_guide.pdf")
    with sync_playwright() as p:
        b = p.chromium.launch()
        page = b.new_page()
        page.set_content(compose(con))
        print([round(x) for x in page.evaluate("[...document.querySelectorAll('.page')].map(s=>s.querySelector('.foot').getBoundingClientRect().top-Math.max(...[...s.children].filter(c=>!c.classList.contains('foot')).map(c=>c.getBoundingClientRect().bottom)))")])
        page.pdf(path=out, prefer_css_page_size=True, print_background=True, tagged=True)
        b.close()
    print("Wrote", out)
