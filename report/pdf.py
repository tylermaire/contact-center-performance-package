"""Writes the monthly performance package as a four page PDF.

Usage: python report/pdf.py 2025-12
Every number and sentence comes from the database, so the same script works for any month.
"""
import datetime as dt
import os
import sys

import duckdb

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
NAVY, BLUE, LIGHT, ORANGE, GREEN, GREY = "#1B3A5C", "#2E75B6", "#9DC3E6", "#C55A11", "#3F8F68", "#5F6B7A"
SOURCE = "a state health insurance marketplace"


def rows(con, sql, args=()):
    cur = con.execute(sql, list(args))
    names = [d[0] for d in cur.description]
    return [dict(zip(names, r)) for r in cur.fetchall()]


n0 = lambda v: f"{v:,.0f}"
pct = lambda v, d=0: f"{100 * v:.{d}f}%"
CSS = """
@page { size: Letter; margin: 0 }
* { box-sizing: border-box }
body { margin: 0; font: 10.8pt/1.42 Calibri, Carlito, 'Segoe UI', sans-serif; color: #22303F; -webkit-print-color-adjust: exact }
.page { width: 8.5in; height: 11in; padding: .62in .7in .5in; position: relative; page-break-after: always; overflow: hidden }
.page:last-child { page-break-after: auto }
h1 { font-size: 27pt; line-height: 1.08; margin: 0 0 6pt; color: #1B3A5C; letter-spacing: -.01em }
h2 { font-size: 15pt; line-height: 1.15; margin: 17pt 0 3pt; color: #1B3A5C }
h2:first-child { margin-top: 0 }
p { margin: 0 0 7pt }
.lead { font-size: 13pt; line-height: 1.4 }
.kick { font-weight: 700; color: #2E75B6; margin: 0 0 5pt }
.note { font-size: 9.4pt; color: #5F6B7A; line-height: 1.38 }
table { border-collapse: collapse; width: 100%; margin: 7pt 0 5pt; font-variant-numeric: tabular-nums }
th { background: #1B3A5C; color: #fff; font-weight: 700; text-align: right; padding: 4.5pt 7pt; font-size: 9.6pt; line-height: 1.15; vertical-align: bottom }
th:first-child, td:first-child { text-align: left; white-space: nowrap }
td { text-align: right; padding: 3.6pt 7pt; border-bottom: .75pt solid #D5DEE8; line-height: 1.2 }
td.s { font-weight: 700; text-align: center } th.s { text-align: center }
.on { color: #1E7B4F; background: #E4F3EA } .watch { color: #8A5700; background: #FFF3CF } .off { color: #B3261E; background: #FBE4E1 }
td.flag { background: #FBE4E1; font-weight: 700 }
tr.sum td { font-weight: 700; background: #E6EDF5; border-bottom: 0 }
.foot { position: absolute; left: .7in; right: .7in; bottom: .34in; display: flex; justify-content: space-between; font-size: 8.6pt; color: #5F6B7A; border-top: .75pt solid #D5DEE8; padding-top: 5pt }
svg { display: block; width: 100%; height: auto } svg text { font-family: Calibri, Carlito, 'Segoe UI', sans-serif }
ol.do { list-style: none; margin: 8pt 0 0; padding: 0 } ol.do li { margin: 0 0 9pt; padding-left: 13pt; border-left: 3pt solid #2E75B6 }
ol.do b { color: #1B3A5C; font-size: 11.8pt }
.two { display: grid; grid-template-columns: 1fr 1fr; gap: 22pt } .two h2 { margin-top: 0 }
#last td { padding-top: 2.7pt; padding-bottom: 2.7pt } #last h2 { margin-top: 12pt } #last h2:first-child { margin-top: 0 } #last ol.do li { margin-bottom: 7pt }
dl { margin: 6pt 0 0; font-size: 9.6pt; line-height: 1.36; columns: 2; column-gap: 22pt } dt { font-weight: 700; color: #1B3A5C } dd { margin: 0 0 5pt; break-before: avoid }
"""


def t(x, y, s, size=11, color=GREY, anchor="start", weight=400):
    return f'<text x="{x:.1f}" y="{y:.1f}" font-size="{size}" fill="{color}" text-anchor="{anchor}" font-weight="{weight}">{s}</text>'


def daily_chart(days, target):
    """Two charts that share the days: calls with a forecast mark, and the share answered in 5 minutes."""
    W, L, R, H1, H2, top, gap = 720, 42, 6, 150, 82, 26, 48
    step = (W - L - R) / len(days)
    bar = min(17, step * .62)
    peak = max(max(d["calls"], d["forecast_calls"]) for d in days)
    ymax = next(v for v in (400, 800, 1200, 1600, 2000, 3000, 4000, 6000, 8000, 10000, 12000) if v >= peak)
    y1 = lambda v: top + H1 - H1 * v / ymax
    base2 = top + H1 + gap + H2
    y2 = lambda v: base2 - H2 * v
    s = t(L, 12, "Calls each day", 12, NAVY, weight=700)
    s += f'<rect x="{W - 214}" y="3" width="10" height="10" rx="1.5" fill="{NAVY}"/>' + t(W - 200, 12, "Calls") + f'<rect x="{W - 158}" y="7" width="16" height="3" fill="{ORANGE}"/>' + t(W - 138, 12, "What we forecast")
    for k in range(0, 5):
        v = ymax * k / 4
        s += f'<line x1="{L}" x2="{W - R}" y1="{y1(v):.1f}" y2="{y1(v):.1f}" stroke="{"#9AA8B7" if k == 0 else "#E3E8EE"}"/>' + t(L - 6, y1(v) + 3.5, n0(v), 10, anchor="end")
    for i, d in enumerate(days):
        x = L + step * (i + .5)
        s += f'<path d="M{x - bar / 2:.1f},{y1(0):.1f}V{y1(d["calls"]) + 2:.1f}q0,-2 2,-2H{x + bar / 2 - 2:.1f}q2,0 2,2V{y1(0):.1f}Z" fill="{NAVY}"/>'
        f = y1(d["forecast_calls"])
        s += f'<rect x="{x - bar / 2 - 3.5:.1f}" y="{f - 1.5:.1f}" width="{bar + 7:.1f}" height="3" fill="{ORANGE}" stroke="#fff" stroke-width=".8"/>'
    y0 = base2 - H2 - 14
    s += t(L, y0, "Answered within 5 minutes", 12, NAVY, weight=700)
    for v in (0, .5, 1):
        s += f'<line x1="{L}" x2="{W - R}" y1="{y2(v):.1f}" y2="{y2(v):.1f}" stroke="{"#9AA8B7" if v == 0 else "#E3E8EE"}"/>' + t(L - 6, y2(v) + 3.5, pct(v), 10, anchor="end")
    for i, d in enumerate(days):
        x = L + step * (i + .5)
        h = y2(d["service_level"] or 0)
        s += f'<rect x="{x - bar / 2:.1f}" y="{h:.1f}" width="{bar:.1f}" height="{max(.8, y2(0) - h):.1f}" fill="{BLUE}"/>'
        s += t(x, base2 + 14, d["period_start"].day, 10, "#22303F", "middle") + t(x, base2 + 26, d["period_start"].strftime("%a")[:2], 8.6, GREY, "middle")
    s += f'<line x1="{L}" x2="{W - R}" y1="{y2(target):.1f}" y2="{y2(target):.1f}" stroke="{ORANGE}" stroke-width="1.6" stroke-dasharray="5 3"/>' + t(W - R, y0, f"Target {pct(target)}", 10.5, "#8F3F0B", "end", 700)
    return f'<svg viewBox="0 0 {W} {base2 + 32}" role="img" aria-label="Calls and share answered within five minutes for each open day">{s}</svg>'


def driver_chart(d):
    parts = [("Short in the plan", d["short_in_the_plan"]), ("More or fewer calls than forecast", d["more_calls"]), ("Longer or shorter calls", d["longer_calls"]), ("More people out than planned", d["more_people_out"]),
             ("Late or off schedule", d["off_schedule"]), ("Overtime worked", d["overtime_worked"])]
    W, label, rowh, top = 720, 218, 27, 22
    lo, run, spans = 0, 0, []
    for _, v in parts:
        spans.append((run, run + v))
        run += v
    lo, hi = min(0, run, *[min(a) for a in spans]), max(0, run, *[max(a) for a in spans])
    pad = 58
    x = lambda v: label + pad + (W - label - 2 * pad) * (v - lo) / (hi - lo)
    s = f'<line x1="{x(0):.1f}" x2="{x(0):.1f}" y1="{top - 6}" y2="{top + rowh * 7}" stroke="#9AA8B7"/>' + t(x(0), top - 10, "Exactly enough hours", 10, GREY, "middle")
    for i, ((name, v), (a, b)) in enumerate(zip(parts, spans)):
        y = top + i * rowh
        s += t(0, y + 17, name, 12, "#22303F")
        s += f'<rect x="{x(min(a, b)):.1f}" y="{y + 4}" width="{max(1.5, abs(x(b) - x(a))):.1f}" height="{rowh - 9}" rx="1.5" fill="{ORANGE if v > 0 else GREEN}"/>'
        s += t(x(max(a, b)) + 6, y + 17, f"{v:+,.0f}", 11.5, "#22303F", weight=700)
        if i < len(parts) - 1:
            s += f'<line x1="{x(b):.1f}" x2="{x(b):.1f}" y1="{y + rowh - 5}" y2="{y + rowh + 4}" stroke="#9AA8B7"/>'
    y = top + 6 * rowh
    s += f'<rect x="0" y="{y + 1}" width="{W}" height="{rowh - 2}" fill="#E6EDF5"/>' + t(6, y + 18, "Total hours short" if run > 0 else "Total: hours to spare", 12, NAVY, weight=700)
    s += f'<rect x="{x(min(0, run)):.1f}" y="{y + 5}" width="{abs(x(run) - x(0)):.1f}" height="{rowh - 10}" rx="1.5" fill="{NAVY}"/>' + t(x(max(0, run)) + 6, y + 18, f"{run:+,.0f}", 12, NAVY, weight=700)
    return f'<svg viewBox="0 0 {W} {top + rowh * 7 + 4}" role="img" aria-label="Causes of the shortage in hours">{s}</svg>'


def heat_map(cells):
    days = [d for d in ("Mon", "Tue", "Wed", "Thu", "Fri") if any(c["d"] == d for c in cells)]
    times = sorted({c["m"] for c in cells if c["d"] in days})
    look = {(c["d"], c["m"]): c["sl"] for c in cells}
    W, L = 720, 42
    w, h = (W - L) / len(times), 23
    mix = lambda a, b, f: "#" + "".join(f"{round(int(a[i:i + 2], 16) * (1 - f) + int(b[i:i + 2], 16) * f):02X}" for i in (1, 3, 5))
    s = ""
    for j, m in enumerate(times):
        if m % 60 == 0:
            s += t(L + w * j + 1, 11, f"{(m // 60 - 1) % 12 + 1} {'am' if m < 720 else 'pm'}", 10.5)
    for i, d in enumerate(days):
        s += t(0, 18 + h * i + 15, d, 11.5, "#22303F")
        for j, m in enumerate(times):
            v = look.get((d, m))
            if v is None:
                continue
            s += f'<rect x="{L + w * j:.1f}" y="{18 + h * i}" width="{w - 1.6:.1f}" height="{h - 1.6}" fill="{mix("#EAF2FA", "#1F5E9A", v)}"/>' + t(L + w * (j + .5) - .8, 18 + h * i + 15, f"{100 * v:.0f}", 10, "#fff" if v > .55 else "#22303F", "middle")
    return f'<svg viewBox="0 0 {W} {18 + h * len(days)}" role="img" aria-label="Share answered within five minutes by weekday and half hour">{s}</svg>'


def compose(con, month):
    end = (month.replace(day=28) + dt.timedelta(days=5)).replace(day=1)
    q = lambda grain, start: (rows(con, "select p.*, d.* exclude (grain, period_start) from periods p left join drivers d using (grain, period_start) where grain = ? and period_start = ?", (grain, start)) or [None])[0]
    m, last = q("Month", month), q("Month", (month - dt.timedelta(days=1)).replace(day=1))
    days = rows(con, "select period_start, calls, forecast_calls, service_level, abandon_rate from periods where grain = 'Day' and period_start >= ? and period_start < ? order by 1", (month, end))
    target = {r["measure"]: r for r in rows(con, "select * from targets")}
    name, short = f"{month:%B %Y}", f"{month:%B}"
    per_person = m["phone_hours"] / m["people_working_avg"]
    causes = {"short_in_the_plan": "The staffing plan came up short, even for the forecast", "more_calls": "Far more people called than we forecast", "longer_calls": "Calls ran longer than we forecast",
              "more_people_out": "More people were out than we planned for", "off_schedule": "Time off schedule left gaps on the phones"}
    top = max(causes, key=lambda k: m[k])
    is_short = m["hours_short"] > 0
    title = causes[top] if is_short else "The team had enough hours this month"
    state = lambda k: (lambda v, a, b, up: ("On target", "on") if (v >= a if up else v <= a) else ("Watch", "watch") if (v >= b if up else v <= b) else ("Off target", "off"))(m[k], target[k]["target"], target[k]["warn"], target[k]["better"] == "higher")
    foot = lambda p: f'<div class="foot"><span>Simulated data, modeled on the published reports of {SOURCE}. Built by Tyler Maire.</span><span>{name}, page {p} of 4</span></div>'

    # page 1
    table = [("Calls", "calls", n0), ("Daily forecast error", "forecast_error", lambda v: pct(v, 1)), ("Answered within 5 minutes", "service_level", lambda v: pct(v, 1)), ("Average hold, minutes", "avg_wait_min", lambda v: f"{v:.1f}"),
             ("Callers who hung up", "abandon_rate", lambda v: pct(v, 1)), ("Handle time, minutes", "handle_min", lambda v: f"{v:.1f}"), ("Occupancy", "occupancy", lambda v: pct(v, 1)), ("Schedule adherence", "adherence", lambda v: pct(v, 1)),
             ("Unplanned absence", "unplanned_absence", lambda v: pct(v, 1)), ("Quality score", "quality", lambda v: f"{v:.1f}"), ("Caller rating, out of 5", "satisfaction", lambda v: f"{v:.2f}")]
    body = ""
    for label, k, show in table:
        g = target.get(k)
        st = state(k) if g else ("", "")
        body += f'<tr><td>{label}</td><td><b>{show(m[k])}</b></td><td>{show(g["target"]) if g else ""}</td><td class="s {st[1]}">{st[0]}</td><td>{show(last[k]) if last else ""}</td></tr>'
    direction = f"{pct(abs(m['over_forecast']))} {'more' if m['over_forecast'] > 0 else 'fewer'} than forecast"
    covered = m["scheduled_phone_hours"] * .9 / m["forecast_work_hours"]
    why = {"short_in_the_plan": f"The forecast called for {n0(m['forecast_work_hours'])} hours on the phones. The plan covered {pct(covered)} of them.",
           "more_calls": f"The extra calls needed about {n0(m['more_calls'])} more hours than the forecast did."}.get(top, "") if is_short else f"There were about {n0(-m['hours_short'])} hours to spare."
    p1 = f"""<section class="page"><p class="kick">Contact center performance package, {name}</p><h1>{title}</h1>
<p class="lead">{n0(m['calls'])} calls came in, {direction}. {why} About {100 * m['abandon_rate']:.0f} of every 100 callers hung up before anyone could help.</p>
<table><tr><th>Measure</th><th>{short}</th><th>Target</th><th class="s">Status</th><th>{f"{last['period_start']:%B}" if last else ""}</th></tr>{body}</table>
<h2>Day by day</h2>{daily_chart(days, target['service_level']['target'])}{foot(1)}</section>"""

    # page 2
    cells = rows(con, "select strftime(work_date, '%a') as d, half_hour_min as m, sum(within_5_min) / nullif(sum(answered), 0) as sl from half_hours where work_date >= ? and work_date < ? group by 1, 2 having count(*) >= 2", (month, end))
    look = {(c["d"], c["m"]): c["sl"] for c in cells if c["sl"] is not None}
    full = {"Mon": "Mondays", "Tue": "Tuesdays", "Wed": "Wednesdays", "Thu": "Thursdays", "Fri": "Fridays"}
    clock = lambda v: f"{(v // 60 - 1) % 12 + 1}:{v % 60:02d}"
    fell = {d: min((mm for (dd, mm), v in look.items() if dd == d and v < .5), default=None) for d in full}
    first = min((d for d in fell if fell[d]), key=lambda d: (fell[d], look[(d, fell[d])]), default=None)
    say = f"{full[first]} fell behind first, by {clock(fell[first])}. " if first else "No weekday fell behind for long. "
    weeks = rows(con, """select c.week_start as w, count(*) as open_days, sum(p.calls) as calls, sum(p.forecast_calls) as f, sum(p.within_5_min) / sum(p.answered) as sl, sum(p.hung_up) / sum(p.calls) as hung,
        sum(p.avg_wait_min * p.answered) / sum(p.answered) as hold from periods p join calendar c on c.work_date = p.period_start where grain = 'Day' and period_start >= ? and period_start < ? group by 1 order by 1""", (month, end))
    wk = "".join(f"<tr><td>{x['w']:%b} {x['w'].day}</td><td>{x['open_days']}</td><td>{n0(x['calls'])}</td><td>{n0(x['f'])}</td><td>{x['calls'] / x['f'] - 1:+.0%}</td><td>{pct(x['sl'])}</td><td>{x['hold']:.1f}</td><td>{pct(x['hung'])}</td></tr>" for x in weeks)
    needed = f"Callers needed about {n0(m['needed_hours'])} hours of help. The team was on the phones for {n0(m['phone_hours'])}."
    p2 = f"""<section class="page"><h2>{"Why callers waited" if is_short else "Where the hours went"}</h2>
<p>{needed} Each bar starts where the one above it ended. Orange adds to the shortage and green eases it.</p>{driver_chart(m)}
<h2>When callers waited</h2><p>{say}Each square shows the share of answered calls picked up within 5 minutes. Darker is better.</p>{heat_map([c for c in cells if c['sl'] is not None])}
<h2>Week by week, against forecast</h2>
<table><tr><th>Week of</th><th>Open days</th><th>Calls</th><th>Forecast</th><th>Over or under</th><th>Within 5 minutes</th><th>Average hold, minutes</th><th>Hung up</th></tr>{wk}
<tr class="sum"><td>{short}</td><td>{m['open_days']}</td><td>{n0(m['calls'])}</td><td>{n0(m['forecast_calls'])}</td><td>{m['over_forecast']:+.0%}</td><td>{pct(m['service_level'])}</td><td>{m['avg_wait_min']:.1f}</td><td>{pct(m['abandon_rate'])}</td></tr></table>
<p class="note">Only days inside {short} are counted, so a week that crosses two months shows its {short} days alone.</p>{foot(2)}</section>"""

    # page 3
    teams = rows(con, """select team, count(*) as n, sum(calls_handled) as calls, sum(calls_handled) / sum(phone_hours) as per_hour, sum(handle_min * calls_handled) / sum(calls_handled) as handle, sum(adherence * phone_hours) / sum(phone_hours) as adherence,
        sum(unplanned_days_out) / count(*) as days_out, sum(quality * reviews) / sum(reviews) as quality, sum(critical_errors) as critical, sum(satisfaction * ratings) / sum(ratings) as rating
        from people_months where month = ? group by 1 order by cast(replace(team, 'Team ', '') as int)""", (month,))
    flag = lambda v, k: ' class="flag"' if (v < target[k]["warn"]) else ""
    tb = "".join(f"<tr><td>{x['team']}</td><td>{x['n']}</td><td>{n0(x['calls'])}</td><td>{x['per_hour']:.2f}</td><td>{x['handle']:.1f}</td><td{flag(x['adherence'], 'adherence')}>{pct(x['adherence'], 1)}</td><td>{x['days_out']:.1f}</td><td{flag(x['quality'], 'quality')}>{x['quality']:.1f}</td><td>{n0(x['critical'])}</td><td{flag(x['rating'], 'satisfaction')}>{x['rating']:.2f}</td></tr>" for x in teams)
    staff = con.execute("select count(*) from people_months where month = ?", [month]).fetchone()[0]
    tb += f"<tr class='sum'><td>All teams</td><td>{staff}</td><td>{n0(m['handled'])}</td><td>{m['calls_per_phone_hour']:.2f}</td><td>{m['handle_min']:.1f}</td><td>{pct(m['adherence'], 1)}</td><td>{sum(x['days_out'] * x['n'] for x in teams) / staff:.1f}</td><td>{m['quality']:.1f}</td><td>{n0(m['critical_errors'])}</td><td>{m['satisfaction']:.2f}</td></tr>"
    time_on = rows(con, """select case when weeks_employed < 12 then 1 when weeks_employed < 52 then 2 else 3 end as g, count(*) as n, sum(calls_handled) / sum(phone_hours) as per_hour, sum(handle_min * calls_handled) / sum(calls_handled) as handle,
        sum(quality * reviews) / sum(reviews) as quality, sum(critical_errors) as critical, sum(reviews) as reviews, sum(satisfaction * ratings) / sum(ratings) as rating, sum(calls_handled) as calls from people_months where month = ? group by 1 order by 1""", (month,))
    names = {1: "First 12 weeks", 2: "12 weeks to a year", 3: "More than a year"}
    tt = "".join(f"<tr><td>{names[x['g']]}</td><td>{x['n']}</td><td>{x['per_hour']:.2f}</td><td>{x['handle']:.1f}</td><td>{x['quality']:.1f}</td><td>{n0(x['critical'])} in {n0(x['reviews'])}</td><td>{x['rating']:.2f}</td></tr>" for x in time_on)
    lowq, lowa, best = min(teams, key=lambda x: x["quality"]), min(teams, key=lambda x: x["adherence"]), max(teams, key=lambda x: x["per_hour"])
    seen = f"{lowq['team']} had the lowest quality score, {lowq['quality']:.1f} against a target of {target['quality']['target']:.0f}. {lowa['team']} was off schedule the most"
    seen += f", and it was also the most productive at {best['per_hour']:.2f} calls an hour, so look at start times before anything else." if lowa is best or lowa["team"] == best["team"] else f". {best['team']} handled the most calls per hour, {best['per_hour']:.2f}."
    new = time_on[0] if time_on[0]["g"] == 1 else None
    old = time_on[-1]
    learned = (f"New people took {new['handle'] - old['handle']:.1f} minutes longer on each call than people with more than a year, and scored {old['quality'] - new['quality']:.1f} points lower in reviews. That is normal. It also means the plan has to count a new hire as less than a full person." if new and new["handle"] > old["handle"]
               else "There were too few new people this month to compare.")
    p3 = f"""<section class="page"><h2>Productivity, quality and attendance</h2><p>{seen}</p>
<table><tr><th>Team</th><th>People</th><th>Calls handled</th><th>Calls per phone hour</th><th>Handle time, min</th><th>Schedule adherence</th><th>Unplanned days out, each</th><th>Quality score</th><th>Critical errors</th><th>Caller rating</th></tr>{tb}</table>
<p class="note">Red cells are past the limit on the Targets sheet: adherence under {pct(target['adherence']['warn'])}, quality under {target['quality']['warn']:.0f}, rating under {target['satisfaction']['warn']:.1f}. A critical error is a failed privacy check.</p>
<h2>What time on the job changes</h2><p>{learned}</p>
<table><tr><th>Time on the job</th><th>People</th><th>Calls per phone hour</th><th>Handle time, min</th><th>Quality score</th><th>Critical errors, in reviews</th><th>Caller rating</th></tr>{tt}</table>
<h2>How to use this page</h2>
<p>Start a coaching talk with the calls, not the ranking. The workbook has a line for every person, and marks anyone with fewer than 3 reviews or 60 calls as too little to judge.</p>
<p>Read productivity beside quality. A short call that has to be made twice costs more than one long call.</p>
<p>Attendance here covers sick days, no shows and late starts. Planned leave is left out, because the plan already allows for it.</p>{foot(3)}</section>"""

    # page 4
    reasons = rows(con, "select * from reasons_months where month = ? order by handle_hours desc", (month,))
    big = max(r["handle_hours"] for r in reasons)
    rt = "".join(f"<tr><td>{r['contact_reason']}</td><td>{n0(r['calls'])}</td><td>{pct(r['share_of_calls'])}</td><td>{r['handle_min']:.1f}</td><td style='width:2.1in;text-align:left'><span style='display:inline-block;height:9pt;width:{1.3 * r['handle_hours'] / big:.2f}in;background:{BLUE};vertical-align:-1.5pt;margin-right:5pt'></span>{n0(r['handle_hours'])}</td><td{' class=flag' if r['called_again_rate'] >= .30 else ''}>{pct(r['called_again_rate'])}</td></tr>" for r in reasons if r["contact_reason"] != "Not recorded")
    find = {r["contact_reason"]: r for r in reasons}
    a, b, c = find["Status check"], find["Account access or password"], find["Document verification"]
    both = a["handle_hours"] + b["handle_hours"]
    hung_again, helped_again = con.execute("select avg(called_again::int) filter (outcome = 'Hung up'), avg(called_again::int) filter (outcome = 'Answered') from calls where call_date >= ? and call_date < ?", [month, end]).fetchone()
    ratio = hung_again / helped_again
    again = f"People who hung up were {'twice' if 1.8 <= ratio < 2.3 else f'{ratio:.1f} times'} as likely to call again within 7 days as people who got through."
    todo = []
    if is_short and top == "short_in_the_plan":
        todo.append((f"Plan for about {m['short_in_the_plan'] / per_person:.0f} more people next {short}.", f"The plan was {n0(m['short_in_the_plan'])} hours under the forecast before the first call came in. Closing that gap in the plan matters more than a better forecast."))
    elif is_short and top == "more_calls":
        todo.append(("Check the forecast every week and add people sooner.", f"Calls ran {pct(m['over_forecast'])} over forecast. A weekly check would have shown the gap in the first week, in time to move leave, meetings and overtime."))
    todo.append(("Let the phone menu finish status checks and password resets.", f"Together they were {pct(a['share_of_calls'] + b['share_of_calls'])} of calls and {n0(both)} hours. Finishing half of them would free about {n0(both / 2)} hours, close to {both / 2 / per_person:.0f} people for the month."))
    todo.append(("Tell people when their papers arrive and when a decision is made.", f"{pct(a['called_again_rate'])} of status callers and {pct(c['called_again_rate'])} of document callers called again within 7 days. A text or email could answer the question first."))
    if new and new["critical"]:
        todo.append(("Start new people on short, simple calls.", f"People in their first 12 weeks had {n0(new['critical'])} of the {n0(m['critical_errors'])} failed privacy checks. Send them status calls first, and review one of their calls every week."))
    lis = "".join(f"<li><b>{h}</b><br>{x}</li>" for h, x in todo[:4])
    p4 = f"""<section class="page" id="last"><h2>What people called about</h2><p>Sorted by hours, because hours are what the team has to cover. {again} Red marks reasons where 30% or more called again.</p>
<table><tr><th>Reason</th><th>Calls</th><th>Share of calls</th><th>Handle time, min</th><th style="text-align:left">Hours</th><th>Called again within 7 days</th></tr>{rt}</table>
<h2>What to do next</h2><ol class="do">{lis}</ol>
<h2>How the numbers are made</h2>
<dl><dt>Answered within 5 minutes</dt><dd>Of calls answered from the line, the share picked up in 300 seconds or less. Callbacks are counted apart.</dd><dt>Hours short</dt><dd>Calls times handle time, minus hours on the phones.</dd>
<dt>Forecast</dt><dd>The same week last year times recent growth, locked three weeks ahead.</dd><dt>About this data</dt><dd>Call volume, handle time and hours follow published reports. Waits, staffing, people, quality, ratings and attendance are simulated.</dd></dl>{foot(4)}</section>"""
    return f'<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Contact center performance package, {name}</title><style>{CSS}</style></head><body>{p1}{p2}{p3}{p4}</body></html>'


def write(con, month, out):
    from playwright.sync_api import sync_playwright
    html = compose(con, month)
    with sync_playwright() as p:
        b = p.chromium.launch()
        page = b.new_page()
        page.set_content(html)
        over = page.evaluate("[...document.querySelectorAll('.page')].map(s=>{const f=s.querySelector('.foot').getBoundingClientRect().top;return Math.round(f-Math.max(...[...s.children].filter(c=>!c.classList.contains('foot')).map(c=>c.getBoundingClientRect().bottom)))})")
        page.pdf(path=out, prefer_css_page_size=True, print_background=True, tagged=True)
        b.close()
    return over


if __name__ == "__main__":
    when = dt.datetime.strptime(sys.argv[1] if len(sys.argv) > 1 else "2025-12", "%Y-%m").date()
    con = duckdb.connect(os.path.join(ROOT, "output", "contact_center.duckdb"), read_only=True)
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(ROOT, "output", f"performance_package_{when:%Y_%m}.pdf")
    print("Wrote", out, "| space left on each page, in pixels:", write(con, when, out))
