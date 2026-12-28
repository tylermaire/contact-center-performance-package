"""Builds the Excel performance package from the database.

XlsxWriter lays out the sheets, formulas and charts. Excelize adds the pivot tables and slicers.
Every number on a report sheet is a formula that reads the data sheets, so changing the month,
the day or a target updates everything.
"""
import datetime as dt
import os
import sys

import duckdb
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as col

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
NAVY, BLUE, PALE, INPUT, GREY = "#1B3A5C", "#2E75B6", "#DCE6F2", "#FFF2CC", "#5F6B7A"
GOOD, WARN, BAD = "#1E7B4F", "#9C6500", "#B3261E"

NOTE = ("Call volume, handle time and opening hours follow the published reports of a state health insurance marketplace. Everything else is simulated: waits, "
        "single calls, people, staffing, quality scores, ratings and attendance. No real caller or employee is in this file.")


def build(con, path, title="Contact Center Performance Package", note=NOTE, flag=None):
    """flag is an optional line for the top and the printed footer of every report sheet, such as "Sample with simulated data"."""
    wb = xlsxwriter.Workbook(path, {"default_date_format": "mmm d, yyyy"})
    wb.set_properties({"title": title, "author": "Tyler Maire", "comments": note})
    wb.set_calc_mode("auto")
    base = {"font_name": "Calibri", "font_size": 11, "valign": "vcenter"}
    wb.formats[0].set_font_name("Calibri")
    cache = {}

    def f(**k):
        key = tuple(sorted(k.items()))
        if key not in cache:
            cache[key] = wb.add_format({**base, **k})
        return cache[key]

    h1 = f(bold=True, font_size=20, font_color=NAVY)
    h2 = f(bold=True, font_size=14, font_color=NAVY)
    head = f(bold=True, font_color="#FFFFFF", bg_color=NAVY, border=1, border_color="#8FA3BC", text_wrap=True, align="center")
    headl = f(bold=True, font_color="#FFFFFF", bg_color=NAVY, border=1, border_color="#8FA3BC", text_wrap=True)
    text, wrap = f(), f(text_wrap=True, valign="top")
    soft = f(font_color=GREY, text_wrap=True, valign="top")
    line = dict(border=1, border_color="#C9D3DF")
    pick = f(bold=True, font_size=13, font_color="#0000FF", bg_color=INPUT, border=2, border_color=NAVY, align="left")
    enter = dict(font_color="#0000FF", bg_color=INPUT, **line)
    INT, DEC1, DEC2, PCT, PCT1 = "#,##0", "#,##0.0", "0.00", "0%", "0.0%"

    names = ["Start here", "Summary", "Daily", "Weekly", "Monthly", "People", "Reasons", "Explore", "Targets", "Definitions", "Checks",
             "calc", "data_months", "data_weeks", "data_days", "data_half_hours", "data_people", "data_reasons", "data_calls"]
    S = {n: wb.add_worksheet(n) for n in names}
    for n in names:
        S[n].set_tab_color(NAVY if n == "Start here" else BLUE if names.index(n) < 8 else "#A6B4C5" if n in ("Targets", "Definitions", "Checks") else "#D5DBE3")

    # ---------------------------------------------------------------- data sheets
    def data(sheet, table, query, formats, widths=11, extra=None):
        ws = S[sheet]
        cur = con.execute(query)
        heads = [d[0] for d in cur.description]
        rows = cur.fetchall()
        n = len(rows)
        columns = [{"header": h, "format": f(num_format=formats[h]) if h in formats else None} for h in heads]
        for name, _ in (extra or []):
            columns.append({"header": name})
        ws.add_table(0, 0, n, len(columns) - 1, {"name": table, "data": rows, "columns": columns, "style": "Table Style Medium 2"})
        for j, (_, formula) in enumerate(extra or []):
            for r in range(2, n + 2):
                ws.write_formula(r - 1, len(heads) + j, formula.format(r=r))
        ws.freeze_panes(1, 1)
        ws.set_column(0, len(columns) - 1, widths)
        ws.set_row(0, 32, f(text_wrap=True))
        where = {h: f"{sheet}!${col(i)}$2:${col(i)}${n + 1}" for i, h in enumerate(heads)}
        for j, (name, _) in enumerate(extra or []):
            where[name] = f"{sheet}!${col(len(heads) + j)}$2:${col(len(heads) + j)}${n + 1}"
        return where, n, rows, heads

    measures = """calls, forecast_calls, over_forecast, forecast_error, service_level, avg_wait_min, median_wait_min, avg_callback_wait_min,
        abandon_rate, callback_rate, repeat_rate, handle_min, talk_min, hold_min, after_call_min, occupancy, calls_per_phone_hour,
        adherence, unplanned_absence, planned_absence, quality, critical_errors, satisfaction, people_scheduled_avg, people_working_avg,
        handled, answered, within_5_min, hung_up, called_back, reviews, ratings, open_days"""
    kinds = {"calls": INT, "forecast_calls": INT, "over_forecast": PCT1, "forecast_error": PCT1, "service_level": PCT1, "avg_wait_min": DEC1, "median_wait_min": DEC1,
             "avg_callback_wait_min": DEC1, "abandon_rate": PCT1, "callback_rate": PCT1, "repeat_rate": PCT1, "handle_min": DEC1, "talk_min": DEC1, "hold_min": DEC1,
             "after_call_min": DEC1, "occupancy": PCT1, "calls_per_phone_hour": DEC2, "adherence": PCT1, "unplanned_absence": PCT1, "planned_absence": PCT1, "quality": DEC1,
             "satisfaction": DEC2, "people_scheduled_avg": DEC1, "people_working_avg": DEC1, "needed_hours": INT, "phone_hours": INT, "hours_short": INT, "short_in_the_plan": INT,
             "more_calls": INT, "longer_calls": INT, "more_people_out": INT, "off_schedule": INT, "overtime_worked": INT, "handled": INT, "answered": INT, "within_5_min": INT,
             "hung_up": INT, "called_back": INT}
    drv = "needed_hours, phone_hours, hours_short, short_in_the_plan, more_calls, longer_calls, more_people_out, off_schedule, overtime_worked"
    M, nm, mrows, mh = data("data_months", "Months", f"""select strftime(p.period_start, '%B %Y') as month, p.period_start as month_start, {', '.join('p.' + x.strip() for x in measures.split(','))},
        {', '.join('d.' + x.strip() for x in drv.split(','))} from periods p join drivers d using (grain, period_start) where grain = 'Month' order by p.period_start""", kinds)
    W, nw, wrows, wh = data("data_weeks", "Weeks", f"""select 'Week of ' || strftime(p.period_start, '%b %-d, %Y') as week, p.period_start as week_start, {', '.join('p.' + x.strip() for x in measures.split(','))},
        {', '.join('d.' + x.strip() for x in drv.split(','))} from periods p join drivers d using (grain, period_start) where grain = 'Week' order by p.period_start""", kinds)
    D, nd, drows, dh = data("data_days", "Days", f"""select p.period_start as day, strftime(p.period_start, '%B %Y') as month, 'Week of ' || strftime(c.week_start, '%b %-d, %Y') as week, strftime(p.period_start, '%a') as weekday,
        {', '.join('p.' + x.strip() for x in measures.split(','))} from periods p join calendar c on c.work_date = p.period_start where grain = 'Day' order by p.period_start""", {**kinds, "day": "ddd, mmm d, yyyy"})
    H, nh, hrows, hh = data("data_half_hours", "HalfHours", """select work_date as day, half_hour_min / 1440.0 as starts, round(forecast_calls, 1) as forecast_calls, calls, answered, within_5_min, hung_up, asked_callback,
        round(line_wait_s / 60.0, 1) as wait_minutes, people_answering, strftime(work_date, '%a') as weekday, strftime(work_date, '%Y-%m') as month, printf('%02d:%02d', cast(half_hour_min // 60 as int), cast(half_hour_min % 60 as int)) as time from half_hours order by 1, 2""",
                               {"day": "mmm d, yyyy", "starts": "h:mm AM/PM", "forecast_calls": DEC1, "wait_minutes": DEC1})
    P, np_, prows, ph = data("data_people", "People", """select strftime(month, '%B %Y') as month, agent_username as person, team, employment_type, weeks_employed, days_worked, calls_handled, round(phone_hours, 2) as phone_hours,
        calls_per_phone_hour, handle_min, adherence, unplanned_days_out, times_late, quality, reviews, critical_errors, satisfaction, ratings, enough_data
        from people_months order by people_months.month, cast(replace(team, 'Team ', '') as int), agent_username""",
                              {"phone_hours": DEC1, "calls_per_phone_hour": DEC2, "handle_min": DEC1, "adherence": PCT1, "quality": DEC1, "satisfaction": DEC2},
                              extra=[("row_shown", '=IF(AND(A{r}=people_month,OR(people_team="All teams",C{r}=people_team)),COUNTIFS(A$2:A{r},people_month,C$2:C{r},IF(people_team="All teams","*",people_team)),"")')])
    Q, nq, qrows, qh = data("data_reasons", "Reasons", """select strftime(month, '%B %Y') as month, contact_reason as reason, calls, share_of_calls, handled, handle_hours, handle_min, called_again_rate, abandon_rate,
        rank() over (partition by reasons_months.month order by handle_hours desc) as hours_rank from reasons_months order by reasons_months.month, handle_hours desc""",
                             {"share_of_calls": PCT1, "handle_hours": DEC1, "handle_min": DEC1, "called_again_rate": PCT1, "abandon_rate": PCT1})
    C, nc, crows, ch = data("data_calls", "Calls", "select month, weekday, call_date, reason, outcome, calls, handle_hours, repeat_calls from pivot_source order by call_date, reason, outcome",
                             {"call_date": "mmm d, yyyy", "handle_hours": DEC2}, widths=14)
    S["data_calls"].set_column(3, 3, 28)
    S["data_people"].set_column(0, 0, 16)
    S["data_reasons"].set_column(0, 1, 26)
    S["data_weeks"].set_column(0, 0, 22)
    S["data_months"].set_column(0, 0, 16)
    S["data_days"].set_column(0, 2, 20)
    S["data_half_hours"].set_column(0, 0, 13)

    # ---------------------------------------------------------------- targets
    ws = S["Targets"]
    ws.set_column("A:A", 3)
    ws.set_column("B:B", 34)
    ws.set_column("C:E", 14)
    ws.set_column("F:F", 60)
    ws.write("B2", "Targets", h1)
    ws.merge_range("B3:F3", "Change a yellow cell and every status in this file follows. These are example targets, not anyone's official goals.", soft)
    for j, t in enumerate(("Measure", "Target", "Off target past", "Better when", "Why it matters")):
        ws.write(4, 1 + j, t, headl)
    why = {"service_level": "The promise most callers notice first.", "abandon_rate": "Each one is a person who still needs help.", "handle_min": "A long average can mean harder calls, new staff or a slow system.",
           "occupancy": "Above about 85% for long, people tire and mistakes rise.", "adherence": "People being where the schedule expects them.", "unplanned_absence": "Sick days and no shows. The plan allows for some.",
           "quality": "Average score from call reviews, out of 100.", "satisfaction": "Average answer to the survey after a call.", "forecast_error": "How far daily calls were from the forecast, ignoring direction.", "repeat_rate": "Callers who had to call again within 7 days."}
    fmt = {"service_level": PCT, "abandon_rate": PCT, "handle_min": DEC1, "occupancy": PCT, "adherence": PCT, "unplanned_absence": PCT, "quality": DEC1, "satisfaction": DEC2, "forecast_error": PCT, "repeat_rate": PCT}
    T = {}
    for i, (m, target, warn, better, label) in enumerate(con.execute("select measure, target, warn, better, label from targets").fetchall()):
        r = 5 + i
        ws.write(r, 1, label, f(**line))
        ws.write(r, 2, target, f(num_format=fmt[m], **enter))
        ws.write(r, 3, warn, f(num_format=fmt[m], **enter))
        ws.write(r, 4, better, f(**line))
        ws.write(r, 5, why[m], f(text_wrap=True, **line))
        T[m] = (f"Targets!$C${r + 1}", f"Targets!$D${r + 1}", better, label)

    def status(value, m):
        t, w, better, _ = T[m]
        a, b = (">=", ">=") if better == "higher" else ("<=", "<=")
        return f'=IF({value}="","",IF({value}{a}{t},"On target",IF({value}{b}{w},"Watch","Off target")))'

    def status_colors(ws, area):
        for word, color, fill in (("On target", GOOD, "#DDF1E6"), ("Watch", WARN, "#FFEB9C"), ("Off target", BAD, "#FBDDDA")):
            ws.conditional_format(area, {"type": "cell", "criteria": "==", "value": f'"{word}"', "format": wb.add_format({"font_color": color, "bg_color": fill, "bold": True})})

    # ---------------------------------------------------------------- calc: helper ranges for charts and lookups
    k = S["calc"]
    k.set_column("A:Z", 13)
    k.write("A1", "Helper cells for the report sheets. Nothing to edit here.", soft)
    k.write("A3", "month row")
    k.write_formula("B3", f"=MATCH(report_month,{M['month']},0)")
    k.write("A4", "day row")
    k.write_formula("B4", f"=MATCH(report_day,{D['day']},0)")
    k.write("A5", "week row")
    k.write_formula("B5", f"=MATCH(report_week,{W['week']},0)")
    k.write("A6", "first day row of month")
    k.write_formula("B6", f"=MATCH(report_month,{D['month']},0)")
    k.write("A7", "days in month")
    k.write_formula("B7", f"=COUNTIF({D['month']},report_month)")
    k.write("A8", "first half hour row")
    k.write_formula("B8", f"=MATCH(report_day,{H['day']},0)")
    k.write("A9", "half hours that day")
    k.write_formula("B9", f"=COUNTIF({H['day']},report_day)")
    k.write("A10", "first day row of week")
    k.write_formula("B10", f"=MATCH(report_week,{D['week']},0)")
    k.write("A11", "days in week")
    k.write_formula("B11", f"=COUNTIF({D['week']},report_week)")
    k.write("A12", "first reason row")
    k.write_formula("B12", f"=MATCH(reason_month,{Q['month']},0)")
    for n, c in (("month_row", "B3"), ("day_row", "B4"), ("week_row", "B5"), ("month_first_day", "B6"), ("month_days", "B7"), ("day_first_half", "B8"), ("day_halves", "B9"), ("week_first_day", "B10"), ("week_days", "B11"), ("reason_first", "B12")):
        wb.define_name(n, f"=calc!${c[0]}${c[1:]}")
    for j, t in enumerate(("day", "calls", "forecast", "within 5 minutes", "target")):
        k.write(13, j, t, head)
    for i in range(27):
        r = 15 + i
        inside = f"ROWS($A$15:$A{r})<=month_days"
        idx = f"month_first_day+ROWS($A$15:$A{r})-1"
        k.write_formula(r - 1, 0, f'=IF({inside},TEXT(INDEX({D["day"]},{idx}),"d"),"")')
        k.write_formula(r - 1, 1, f'=IF({inside},INDEX({D["calls"]},{idx}),"")', f(num_format=INT))
        k.write_formula(r - 1, 2, f'=IF({inside},INDEX({D["forecast_calls"]},{idx}),"")', f(num_format=INT))
        k.write_formula(r - 1, 3, f'=IF({inside},INDEX({D["service_level"]},{idx}),"")', f(num_format=PCT))
        k.write_formula(r - 1, 4, f"={T['service_level'][0]}", f(num_format=PCT))

    months = [r[0] for r in mrows]
    pickm = "December 2025"
    lists = f"={M['month']}"

    # ---------------------------------------------------------------- summary
    ws = S["Summary"]
    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 33)
    ws.set_column("C:C", 14)
    ws.set_column("D:D", 11)
    ws.set_column("E:E", 12)
    ws.set_column("F:F", 12)
    ws.set_column("G:G", 12)
    ws.set_column("H:H", 19)
    ws.set_column("I:I", 3)
    ws.set_column("J:P", 11.5)
    ws.set_row(1, 30)
    ws.write("B2", "Performance summary", h1)
    ws.write("B4", "Month", f(bold=True, align="right", indent=1))
    ws.merge_range("C4:E4", pickm, pick)
    ws.data_validation("C4", {"validate": "list", "source": lists, "input_title": "Pick a month", "input_message": "Everything on this sheet follows."})
    wb.define_name("report_month", "=Summary!$C$4")
    ws.write("F4", "Pick a month from the yellow list.", f(font_color=GREY))
    mv = lambda m, shift="": f"INDEX({M[m]},month_row{shift})"
    ws.merge_range("B6:P6", "", None)
    ws.write_formula("B6", f'="Calls came in "&TEXT(ABS({mv("over_forecast")}),"0%")&IF({mv("over_forecast")}>=0," over"," under")&" the forecast. "&TEXT({mv("service_level")},"0%")&" of answered calls were picked up within 5 minutes, against a target of "&TEXT({T["service_level"][0]},"0%")&". About "&TEXT(100*{mv("abandon_rate")},"0")&" of every 100 callers hung up."', f(bold=True, font_size=13, font_color=NAVY, text_wrap=True))
    ws.merge_range("B7:P7", "", None)
    ws.write_formula("B7", f'=IF({mv("hours_short")}>0,"The team was short by about "&TEXT({mv("hours_short")},"#,##0")&" hours on the phones. The biggest cause: "&INDEX({{"the plan had too few hours","more calls than forecast","longer calls than forecast","more people out than planned","time off schedule"}},MATCH(MAX(B26:B30),B26:B30,0))&".","The team had about "&TEXT(-{mv("hours_short")},"#,##0")&" hours to spare this month.")'.replace("B26:B30", "C28:C32"), f(font_size=12, text_wrap=True))
    ws.set_row(5, 34)
    ws.set_row(6, 20)
    for j, t in enumerate(("Measure", "This month", "Target", "Status", "Last month", "Change", "All months")):
        ws.write(8, 1 + j, t, headl if j == 0 else head)
    rows = [("Calls", "calls", INT, None), ("Daily forecast error", "forecast_error", PCT1, "forecast_error"), ("Answered within 5 minutes", "service_level", PCT1, "service_level"),
            ("Average hold, minutes", "avg_wait_min", DEC1, None), ("Average wait for a callback, minutes", "avg_callback_wait_min", DEC1, None), ("Callers who hung up", "abandon_rate", PCT1, "abandon_rate"),
            ("Handle time, minutes", "handle_min", DEC1, "handle_min"), ("Occupancy", "occupancy", PCT1, "occupancy"), ("Calls handled per phone hour", "calls_per_phone_hour", DEC2, None),
            ("Schedule adherence", "adherence", PCT1, "adherence"), ("Unplanned absence", "unplanned_absence", PCT1, "unplanned_absence"), ("Quality score", "quality", DEC1, "quality"),
            ("Caller rating, out of 5", "satisfaction", DEC2, "satisfaction"), ("Repeat calls within 7 days", "repeat_rate", PCT1, "repeat_rate")]
    for i, (label, m, nf, t) in enumerate(rows):
        r = 9 + i
        ws.write(r, 1, label, f(**line))
        ws.write_formula(r, 2, f"={mv(m)}", f(num_format=nf, bold=True, **line))
        ws.write_formula(r, 3, f"={T[t][0]}" if t else '=""', f(num_format=fmt[t] if t else INT, font_color=GREY, **line))
        ws.write_formula(r, 4, status(f"C{r + 1}", t) if t else '=""', f(align="center", **line))
        ws.write_formula(r, 5, f'=IF(month_row>1,{mv(m, "-1")},"")', f(num_format=nf, **line))
        change = f'=IF(F{r + 1}="","",C{r + 1}-F{r + 1})' if nf != INT else f'=IF(F{r + 1}="","",C{r + 1}/F{r + 1}-1)'
        sign = {PCT1: '+0.0%;-0.0%;0.0%', DEC1: "+0.0;-0.0;0.0", DEC2: "+0.00;-0.00;0.00", INT: "+0%;-0%;0%"}[nf]
        ws.write_formula(r, 6, change, f(num_format=sign, **line))
        ws.write_blank(r, 7, None, f(**line))
        ws.add_sparkline(r, 7, {"range": M[m], "series_color": BLUE, "markers": False, "last_point": True, "last_color": NAVY, "weight": 1.75})
    status_colors(ws, "E10:E23")
    ws.write("B26", "Where the hours went", h2)
    ws.write(26, 1, "Hours on the phones", headl)
    ws.write(26, 2, "Hours", head)
    parts = [("Short in the plan", "short_in_the_plan"), ("More calls than forecast", "more_calls"), ("Longer calls than forecast", "longer_calls"), ("More people out than planned", "more_people_out"),
             ("Late or off schedule", "off_schedule"), ("Overtime worked", "overtime_worked")]
    signed = "+#,##0;-#,##0;0"
    for i, (label, m) in enumerate(parts):
        ws.write(27 + i, 1, label, f(**line))
        ws.write_formula(27 + i, 2, f"={mv(m)}", f(num_format=signed, **line))
    ws.write(33, 1, "Total hours short", f(bold=True, bg_color=PALE, **line))
    ws.write_formula(33, 2, "=SUM(C28:C33)", f(num_format=signed, bold=True, bg_color=PALE, **line))
    ws.merge_range("B35:C39", "Plus adds to the shortage, minus eases it. A negative total means there were hours to spare. Callers needed hours equal to calls times handle time.", soft)

    def chart(kind, title, w, h, **sub):
        c = wb.add_chart({"type": kind, **sub})
        c.set_title({"name": title, "name_font": {"name": "Calibri", "size": 13, "bold": True, "color": NAVY}, "overlay": False, "layout": {"x": .02, "y": .03}})
        c.set_size({"width": w, "height": h})
        c.set_chartarea({"border": {"color": "#C9D3DF"}})
        c.set_legend({"position": "top", "font": {"name": "Calibri", "size": 10}, "overlay": False})
        return c

    axis = {"num_font": {"name": "Calibri", "size": 9, "color": GREY}, "line": {"color": "#C9D3DF"}}
    grid = {"visible": True, "line": {"color": "#E3E8EE"}}
    c1 = chart("column", "Calls by day, against forecast", 660, 300)
    c1.add_series({"name": "Calls", "categories": "=calc!$A$15:$A$41", "values": "=calc!$B$15:$B$41", "fill": {"color": NAVY}, "gap": 60, "overlap": -5})
    c1.add_series({"name": "Forecast", "categories": "=calc!$A$15:$A$41", "values": "=calc!$C$15:$C$41", "fill": {"color": "#9DC3E6"}})
    c1.set_x_axis({**axis, "name": "Day of the month", "name_font": {"name": "Calibri", "size": 9, "bold": False, "color": GREY}})
    c1.set_y_axis({**axis, "major_gridlines": grid, "num_format": INT})
    ws.insert_chart("J9", c1)
    c2 = chart("column", "Answered within 5 minutes, by day", 660, 280)
    c2.add_series({"name": "Answered within 5 minutes", "categories": "=calc!$A$15:$A$41", "values": "=calc!$D$15:$D$41", "fill": {"color": BLUE}, "gap": 60})
    tl = wb.add_chart({"type": "line"})
    tl.add_series({"name": "Target", "categories": "=calc!$A$15:$A$41", "values": "=calc!$E$15:$E$41", "line": {"color": "#C55A11", "width": 2}})
    c2.combine(tl)
    c2.set_x_axis({**axis, "name": "Day of the month", "name_font": {"name": "Calibri", "size": 9, "bold": False, "color": GREY}})
    c2.set_y_axis({**axis, "major_gridlines": grid, "num_format": PCT, "min": 0, "max": 1})
    ws.insert_chart("J25", c2)
    c3 = chart("bar", "What made us short of hours", 478, 236)
    c3.add_series({"name": "Hours", "categories": "=Summary!$B$28:$B$33", "values": "=Summary!$C$28:$C$33", "fill": {"color": "#C55A11"}, "invert_if_negative": True, "invert_if_negative_color": "#7FB69A", "gap": 45})
    c3.set_y_axis({**axis, "reverse": True, "label_position": "low"})
    c3.set_x_axis({**axis, "major_gridlines": grid, "num_format": INT})
    c3.set_legend({"none": True})
    ws.insert_chart("D26", c3, {"x_offset": 6, "y_offset": 2})
    ws.freeze_panes(4, 0)

    # ---------------------------------------------------------------- daily
    ws = S["Daily"]
    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 21)
    ws.set_column("C:J", 12.5)
    ws.set_column("K:K", 3)
    ws.set_column("L:R", 11)
    ws.set_row(1, 30)
    ws.write("B2", "Daily report", h1)
    ws.write("B4", "Day", f(bold=True, align="right", indent=1))
    ws.merge_range("C4:E4", dt.date(2025, 12, 8), f(bold=True, font_size=13, font_color="#0000FF", bg_color=INPUT, border=2, border_color=NAVY, align="left", num_format="dddd, mmmm d, yyyy"))
    ws.data_validation("C4", {"validate": "list", "source": f"={D['day']}", "input_title": "Pick a day", "input_message": "Only days the lines were open are listed.", "error_title": "Closed that day", "error_message": "Pick a day from the list."})
    wb.define_name("report_day", "=Daily!$C$4")
    ws.write("F4", "Pick a day from the yellow list.", f(font_color=GREY))
    dv = lambda m: f"INDEX({D[m]},day_row)"
    tiles = [("Calls", "calls", INT), ("Forecast", "forecast_calls", INT), ("Within 5 minutes", "service_level", PCT), ("Average hold, min", "avg_wait_min", DEC1), ("Hung up", "abandon_rate", PCT),
             ("Callback wait, min", "avg_callback_wait_min", INT), ("Handle time, min", "handle_min", DEC1), ("People working", "people_working_avg", INT)]
    for j, (label, m, nf) in enumerate(tiles):
        ws.write(5, 2 + j, label, head)
        ws.write_formula(6, 2 + j, f'=IF({dv(m)}="","",{dv(m)})', f(num_format=nf, bold=True, font_size=15, align="center", font_color=NAVY, **line))
    ws.write(5, 1, "The day", headl)
    ws.write_formula(6, 1, f'=IF({dv("over_forecast")}>=0,"+","")&TEXT({dv("over_forecast")},"0%")&" vs. forecast"', f(bold=True, **line))
    ws.set_row(5, 32)
    ws.set_row(6, 26)
    for j, t in enumerate(("Half hour from", "Calls", "Forecast", "Difference", "Answered", "Within 5 minutes", "Hung up", "Asked for a callback", "People answering")):
        ws.write(8, 1 + j, t, headl if j == 0 else head)
    ws.set_row(8, 32)
    hv = lambda m, r: f"INDEX({H[m]},day_first_half+ROWS($B$10:$B{r})-1)"
    for i in range(24):
        r = 10 + i
        on = f"ROWS($B$10:$B{r})<=day_halves"
        for j, (expr, nf) in enumerate(((hv("starts", r), "h:mm AM/PM"), (hv("calls", r), INT), (hv("forecast_calls", r), INT), (f"{hv('calls', r)}-{hv('forecast_calls', r)}", signed), (hv("answered", r), INT),
                                        (f"IF({hv('answered', r)}=0,\"\",{hv('within_5_min', r)}/{hv('answered', r)})", PCT), (hv("hung_up", r), INT), (hv("asked_callback", r), INT), (hv("people_answering", r), INT))):
            ws.write_formula(r - 1, 1 + j, f'=IF({on},{expr},"")', f(num_format=nf, align="left" if j == 0 else "right", **line))
    ws.write(33, 1, "Whole day", f(bold=True, bg_color=PALE, **line))
    for j, c_ in enumerate("CDEFGHIJ"):
        formula = {"G": '=IF(F34=0,"",SUMPRODUCT((data_half_hours!$A$2:$A$%d=report_day)*data_half_hours!$F$2:$F$%d)/F34)' % (nh + 1, nh + 1), "J": "=MAX(J10:J33)"}.get(c_, f"=SUM({c_}10:{c_}33)")
        ws.write_formula(33, 2 + j, formula, f(num_format=PCT if c_ == "G" else signed if c_ == "E" else INT, bold=True, bg_color=PALE, **line))
    ws.write(34, 9, "Most at once", f(font_color=GREY, font_size=9, align="right"))
    ws.conditional_format("G10:G33", {"type": "3_color_scale", "min_type": "num", "min_value": 0, "mid_type": "num", "mid_value": .5, "max_type": "num", "max_value": 1, "min_color": "#F4B6AF", "mid_color": "#FFE699", "max_color": "#A9D8BF"})
    ws.conditional_format("I10:I33", {"type": "data_bar", "bar_color": "#9DC3E6", "bar_solid": True})
    ws.conditional_format("H10:H33", {"type": "data_bar", "bar_color": "#F4B6AF", "bar_solid": True})
    c4 = chart("column", "Calls through the day, against forecast", 640, 330)
    c4.add_series({"name": "Calls", "categories": "=Daily!$B$10:$B$33", "values": "=Daily!$C$10:$C$33", "fill": {"color": NAVY}, "gap": 50, "overlap": -5})
    c4.add_series({"name": "Forecast", "categories": "=Daily!$B$10:$B$33", "values": "=Daily!$D$10:$D$33", "fill": {"color": "#9DC3E6"}})
    c4.set_x_axis({**axis, "num_format": "h AM/PM", "interval_unit": 2, "text_axis": True})
    c4.set_y_axis({**axis, "major_gridlines": grid, "num_format": INT, "min": 0})
    ws.insert_chart("L6", c4)
    c5 = chart("column", "What happened to callers, by half hour", 640, 300, subtype="stacked")
    for name, c_, color in (("Answered", "F", BLUE), ("Asked for a callback", "I", "#9DC3E6"), ("Hung up", "H", "#C55A11")):
        c5.add_series({"name": name, "categories": "=Daily!$B$10:$B$33", "values": f"=Daily!${c_}$10:${c_}$33", "fill": {"color": color}, "border": {"color": "#FFFFFF", "width": .5}, "gap": 40})
    c5.set_x_axis({**axis, "num_format": "h AM/PM", "interval_unit": 2, "text_axis": True})
    c5.set_y_axis({**axis, "major_gridlines": grid, "num_format": INT})
    ws.insert_chart("L23", c5)
    ws.freeze_panes(4, 0)

    # ---------------------------------------------------------------- weekly
    ws = S["Weekly"]
    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 24)
    ws.set_column("C:M", 12)
    ws.set_row(1, 30)
    ws.write("B2", "Weekly report", h1)
    ws.write("B4", "Week", f(bold=True, align="right", indent=1))
    ws.merge_range("C4:E4", "Week of Dec 7, 2025", pick)
    ws.data_validation("C4", {"validate": "list", "source": f"={W['week']}", "input_title": "Pick a week", "input_message": "Weeks start on Sunday."})
    wb.define_name("report_week", "=Weekly!$C$4")
    ws.write("F4", "Pick a week from the yellow list.", f(font_color=GREY))
    heads = [("Day", "day", "ddd, mmm d"), ("Calls", "calls", INT), ("Forecast", "forecast_calls", INT), ("Over or under", "over_forecast", "+0%;-0%;0%"), ("Within 5 minutes", "service_level", PCT), ("Average hold, min", "avg_wait_min", DEC1),
             ("Hung up", "abandon_rate", PCT), ("Handle time, min", "handle_min", DEC1), ("Occupancy", "occupancy", PCT), ("Adherence", "adherence", PCT), ("Unplanned absence", "unplanned_absence", PCT1), ("People working", "people_working_avg", INT)]
    for j, (t, _, _) in enumerate(heads):
        ws.write(5, 1 + j, t, headl if j == 0 else head)
    ws.set_row(5, 32)
    for i in range(7):
        r = 7 + i
        for j, (_, m, nf) in enumerate(heads):
            ws.write_formula(r - 1, 1 + j, f'=IF(ROWS($B$7:$B{r})<=week_days,INDEX({D[m]},week_first_day+ROWS($B$7:$B{r})-1),"")', f(num_format=nf, align="left" if j == 0 else "right", **line))
    for r, label, shift in ((13, "This week", ""), (14, "Week before", "-1")):
        ws.write(r, 1, label, f(bold=not shift, bg_color=PALE, **line))
        for j, (_, m, nf) in enumerate(heads[1:]):
            v = f"INDEX({W[m]},week_row{shift})"
            ws.write_formula(r, 2 + j, f'=IF(week_row{shift}<1,"",{v})' if shift else f"={v}", f(num_format=nf, bold=not shift, bg_color=PALE, **line))
    ws.write(15, 1, "Change", f(italic=True, **line))
    for j, (_, m, nf) in enumerate(heads[1:]):
        c_ = col(2 + j)
        ws.write_formula(15, 2 + j, f'=IF({c_}15="","",{c_}14-{c_}15)', f(num_format={INT: "+#,##0;-#,##0;0", DEC1: "+0.0;-0.0;0.0"}.get(nf, "+0.0%;-0.0%;0.0%"), italic=True, **line))
    ws.merge_range("B17:M17", "Weeks count every call once, so the weekly line is not an average of the days.", soft)
    c6 = chart("column", "Calls and forecast by day", 560, 290)
    c6.add_series({"name": "Calls", "categories": "=Weekly!$B$7:$B$13", "values": "=Weekly!$C$7:$C$13", "fill": {"color": NAVY}, "gap": 70, "overlap": -5})
    c6.add_series({"name": "Forecast", "categories": "=Weekly!$B$7:$B$13", "values": "=Weekly!$D$7:$D$13", "fill": {"color": "#9DC3E6"}})
    c6.set_x_axis({**axis, "text_axis": True, "num_format": "ddd d"})
    c6.set_y_axis({**axis, "major_gridlines": grid, "num_format": INT})
    ws.insert_chart("B19", c6)
    c7 = chart("line", "All weeks: calls against forecast", 640, 290)
    c7.add_series({"name": "Calls", "categories": f"={W['week_start']}", "values": f"={W['calls']}", "line": {"color": NAVY, "width": 2.25}})
    c7.add_series({"name": "Forecast", "categories": f"={W['week_start']}", "values": f"={W['forecast_calls']}", "line": {"color": "#9DC3E6", "width": 2.25}})
    c7.set_x_axis({**axis, "date_axis": True, "num_format": "mmm", "major_unit": 1, "major_unit_type": "months"})
    c7.set_y_axis({**axis, "major_gridlines": grid, "num_format": INT})
    ws.insert_chart("H19", c7)
    ws.freeze_panes(4, 0)

    # ---------------------------------------------------------------- monthly
    ws = S["Monthly"]
    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 34)
    ws.set_column(2, 1 + nm, 10.5)
    ws.set_column(2 + nm, 2 + nm, 10)
    ws.set_row(1, 30)
    ws.write("B2", "Month by month", h1)
    ws.merge_range(2, 1, 2, 1 + nm, "Colors compare each month with the Targets sheet. Green is on target, yellow is close, red is off.", soft)
    ws.write(4, 1, "Measure", headl)
    for j in range(nm):
        ws.write_formula(4, 2 + j, f"=INDEX({M['month_start']},{j + 1})", f(bold=True, font_color="#FFFFFF", bg_color=NAVY, border=1, border_color="#8FA3BC", align="center", num_format="mmm yy"))
    ws.write(4, 2 + nm, "Target", head)
    allrows = [("Calls", "calls", INT, None), ("Forecast", "forecast_calls", INT, None)] + rows[1:] + [("Critical quality errors", "critical_errors", INT, None), ("People working, average day", "people_working_avg", INT, None), ("Hours short", "hours_short", signed, None)]
    for i, (label, m, nf, t) in enumerate(allrows):
        r = 5 + i
        ws.write(r, 1, label, f(**line))
        for j in range(nm):
            ws.write_formula(r, 2 + j, f"=INDEX({M[m]},{j + 1})", f(num_format=nf, **line))
        ws.write_formula(r, 2 + nm, f"={T[t][0]}" if t else '=""', f(num_format=fmt[t] if t else INT, font_color=GREY, **line))
        if t:
            area = f"C{r + 1}:{col(1 + nm)}{r + 1}"
            up = T[t][2] == "higher"
            ws.conditional_format(area, {"type": "cell", "criteria": ">=" if up else "<=", "value": f"={T[t][0]}", "format": wb.add_format({"bg_color": "#DDF1E6"}), "stop_if_true": True})
            ws.conditional_format(area, {"type": "cell", "criteria": ">=" if up else "<=", "value": f"={T[t][1]}", "format": wb.add_format({"bg_color": "#FFEB9C"}), "stop_if_true": True})
            ws.conditional_format(area, {"type": "cell", "criteria": "<" if up else ">", "value": f"={T[t][1]}", "format": wb.add_format({"bg_color": "#FBDDDA"})})
    last = 5 + len(allrows)
    c8 = chart("column", "Calls by month, against forecast", 560, 290)
    c8.add_series({"name": "Calls", "categories": f"={M['month_start']}", "values": f"={M['calls']}", "fill": {"color": NAVY}, "gap": 70, "overlap": -5})
    c8.add_series({"name": "Forecast", "categories": f"={M['month_start']}", "values": f"={M['forecast_calls']}", "fill": {"color": "#9DC3E6"}})
    c8.set_x_axis({**axis, "num_format": "mmm", "text_axis": True})
    c8.set_y_axis({**axis, "major_gridlines": grid, "num_format": INT})
    ws.insert_chart(last + 1, 1, c8)
    c9 = chart("line", "Answered within 5 minutes and callers who hung up", 560, 290)
    c9.add_series({"name": "Answered within 5 minutes", "categories": f"={M['month_start']}", "values": f"={M['service_level']}", "line": {"color": BLUE, "width": 2.5}, "marker": {"type": "circle", "size": 6, "fill": {"color": BLUE}, "border": {"color": "#FFFFFF"}}})
    c9.add_series({"name": "Hung up", "categories": f"={M['month_start']}", "values": f"={M['abandon_rate']}", "line": {"color": "#C55A11", "width": 2.5}, "marker": {"type": "circle", "size": 6, "fill": {"color": "#C55A11"}, "border": {"color": "#FFFFFF"}}})
    c9.set_x_axis({**axis, "num_format": "mmm", "text_axis": True})
    c9.set_y_axis({**axis, "major_gridlines": grid, "num_format": PCT, "min": 0, "max": 1})
    ws.insert_chart(last + 1, 6, c9, {"x_offset": 40})
    ws.freeze_panes(5, 2)

    # ---------------------------------------------------------------- people
    ws = S["People"]
    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 11)
    ws.set_column("C:D", 12)
    ws.set_column("E:P", 10.5)
    ws.set_column("Q:Q", 27)
    ws.set_row(1, 30)
    ws.write("B2", "Scorecards", h1)
    ws.write("B4", "Month", f(bold=True, align="right", indent=1))
    ws.merge_range("C4:E4", "", pick)
    ws.write_formula("C4", "=report_month", pick)
    ws.data_validation("C4", {"validate": "list", "source": lists, "input_title": "Pick a month", "input_message": "Follows the Summary sheet until you pick another month here."})
    ws.write("G4", "Team", f(bold=True, align="right", indent=1))
    ws.merge_range("H4:I4", "All teams", pick)
    ws.data_validation("H4", {"validate": "list", "source": ["All teams"] + [f"Team {i}" for i in range(1, 11)]})
    wb.define_name("people_month", "=People!$C$4")
    wb.define_name("people_team", "=People!$H$4")
    ws.write("K4", "Names are codes. Sorted by team. Use this to coach, not to rank.", f(font_color=GREY))
    cols = [("Person", "person", None), ("Team", "team", None), ("Employment", "employment_type", None), ("Weeks employed", "weeks_employed", INT), ("Days worked", "days_worked", INT), ("Calls handled", "calls_handled", INT),
            ("Calls per phone hour", "calls_per_phone_hour", DEC2), ("Handle time, min", "handle_min", DEC1), ("Adherence", "adherence", PCT), ("Unplanned days out", "unplanned_days_out", INT), ("Times late", "times_late", INT),
            ("Quality score", "quality", DEC1), ("Reviews", "reviews", INT), ("Critical errors", "critical_errors", INT), ("Caller rating", "satisfaction", DEC2)]
    for j, (t, _, _) in enumerate(cols):
        ws.write(5, 1 + j, t, headl if j == 0 else head)
    ws.write(5, 16, "Note", headl)
    ws.set_row(5, 32)
    crit = f"{P['month']},people_month,{P['team']},IF(people_team=\"All teams\",\"*\",people_team)"
    ws.write(6, 1, "Average", f(bold=True, bg_color=PALE, **line))
    for j, (_, m, nf) in enumerate(cols[1:]):
        if m in ("team", "employment_type"):
            ws.write_formula(6, 2 + j, f"=COUNTIFS({crit})&\" people\"" if m == "team" else '=""', f(bold=True, bg_color=PALE, **line))
        elif m == "calls_per_phone_hour":
            ws.write_formula(6, 2 + j, f"=IFERROR(SUMIFS({P['calls_handled']},{crit})/SUMIFS({P['phone_hours']},{crit}),\"\")", f(num_format=nf, bold=True, bg_color=PALE, **line))
        else:
            ws.write_formula(6, 2 + j, f"=IFERROR(AVERAGEIFS({P[m]},{crit}),\"\")", f(num_format=DEC1 if nf == INT else nf, bold=True, bg_color=PALE, **line))
    ws.write(6, 16, "", f(bg_color=PALE, **line))
    most = max(sum(1 for r in prows if r[0] == m) for m in months)
    for i in range(most):
        r = 8 + i
        row = f"MATCH(ROWS($B$8:$B{r}),{P['row_shown']},0)"
        for j, (_, m, nf) in enumerate(cols):
            v = f"INDEX({P[m]},{row})"
            blank = f'IF({v}="","",{v})' if m in ("quality", "satisfaction", "calls_per_phone_hour", "handle_min", "adherence") else v
            ws.write_formula(r - 1, 1 + j, f'=IFERROR({blank},"")', f(num_format=nf or "@" if nf else "General", align="left" if j < 3 else "right", **line))
        ws.write_formula(r - 1, 16, f'=IF(B{r}="","",IF(G{r}<60,"Few calls this month",IF(N{r}<3,"Too few reviews to judge",IF(O{r}>0,"Critical error, review now",IF(E{r}<12,"New, still learning","")))))', f(font_color=GREY, **line))
    end = 7 + most
    ws.conditional_format(f"H8:H{end}", {"type": "data_bar", "bar_color": "#9DC3E6", "bar_solid": True})
    for c_, t in (("J", "adherence"), ("M", "quality"), ("P", "satisfaction")):
        ws.conditional_format(f"{c_}8:{c_}{end}", {"type": "formula", "criteria": f'=AND({c_}8<>"",{c_}8<{T[t][1]})', "format": wb.add_format({"bg_color": "#FBDDDA"})})
    ws.conditional_format(f"O8:O{end}", {"type": "cell", "criteria": ">", "value": 0, "format": wb.add_format({"bg_color": "#FBDDDA", "bold": True})})
    ws.freeze_panes(7, 2)

    # ---------------------------------------------------------------- reasons
    ws = S["Reasons"]
    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 29)
    ws.set_column("C:H", 12.5)
    ws.set_column("I:J", 13)
    ws.set_column("K:K", 3)
    ws.set_column("L:L", 30)
    ws.set_column("M:M", 9)
    ws.set_row(1, 30)
    ws.write("B2", "What people call about", h1)
    ws.write("B4", "Month", f(bold=True, align="right", indent=1))
    ws.merge_range("C4:E4", "", pick)
    ws.write_formula("C4", "=report_month", pick)
    ws.data_validation("C4", {"validate": "list", "source": lists, "input_title": "Pick a month", "input_message": "Follows the Summary sheet until you pick another month here."})
    wb.define_name("reason_month", "=Reasons!$C$4")
    ws.write("F4", "Sorted by hours, because hours are what a team has to cover.", f(font_color=GREY))
    for j, t in enumerate(("Reason", "Calls", "Share of calls", "Handle time, min", "Hours", "Called again within 7 days", "Hung up", "Finished in the menu", "Hours it would free")):
        ws.write(5, 1 + j, t, headl if j == 0 else head)
    ws.set_row(5, 48)
    try_ = {"Status check": .5, "Account access or password": .4, "Tax form": .6}
    fixed = sorted({q[1] for q in qrows})
    nr = len(fixed)
    ws.write(5, 11, "What if the phone menu finished this share?", headl)
    ws.write(5, 12, "Share", head)
    for i, name in enumerate(fixed):
        ws.write(6 + i, 11, name, f(**line))
        ws.write_number(6 + i, 12, try_.get(name, 0), f(num_format=PCT, align="center", **enter))
    ws.merge_range(6 + nr, 11, 8 + nr, 12, "Type your own shares in the yellow cells. The starting numbers are guesses to show how it works.", soft)
    for i in range(nr):
        r = 7 + i
        v = lambda m: f"INDEX({Q[m]},reason_first+ROWS($B$7:$B{r})-1)"
        for j, (m, nf) in enumerate((("reason", None), ("calls", INT), ("share_of_calls", PCT), ("handle_min", DEC1), ("handle_hours", INT), ("called_again_rate", PCT), ("abandon_rate", PCT))):
            ws.write_formula(r - 1, 1 + j, f"={v(m)}", f(num_format=nf or "General", align="left" if j == 0 else "right", **line))
        ws.write_formula(r - 1, 8, f"=INDEX($M$7:$M${6 + nr},MATCH(B{r},$L$7:$L${6 + nr},0))", f(num_format=PCT, **line))
        ws.write_formula(r - 1, 9, f"=F{r}*I{r}", f(num_format=INT, **line))
    tr = 7 + nr
    ws.write(tr - 1, 1, "Total", f(bold=True, bg_color=PALE, **line))
    for j, c_ in enumerate("CDEFGHIJ"):
        formula = {"C": f"=SUM(C7:C{tr - 1})", "D": f"=SUM(D7:D{tr - 1})", "E": f"=F{tr}*60/SUMIFS({Q['handled']},{Q['month']},reason_month)", "F": f"=SUM(F7:F{tr - 1})", "G": f"=SUMPRODUCT(C7:C{tr - 1},G7:G{tr - 1})/C{tr}", "H": f"=SUMPRODUCT(C7:C{tr - 1},H7:H{tr - 1})/C{tr}", "I": f"=SUMPRODUCT(C7:C{tr - 1},I7:I{tr - 1})/C{tr}", "J": f"=SUM(J7:J{tr - 1})"}[c_]
        ws.write_formula(tr - 1, 2 + j, formula, f(num_format={"C": INT, "D": PCT, "E": DEC1, "F": INT, "G": PCT, "H": PCT, "I": PCT, "J": INT}[c_], bold=True, bg_color=PALE, **line))
    ws.merge_range(tr, 1, tr, 9, "", None)
    ws.write_formula(tr, 1, f'="Finishing "&TEXT(I{tr},"0%")&" of calls in the menu would free about "&TEXT(J{tr},"#,##0")&" hours in "&reason_month&", or roughly "&TEXT(J{tr}/(INDEX({M["phone_hours"]},MATCH(reason_month,{M["month"]},0))/INDEX({M["people_working_avg"]},MATCH(reason_month,{M["month"]},0))),"0")&" people on the phones all month."', f(bold=True, font_size=12, font_color=NAVY, text_wrap=True))
    ws.set_row(tr, 34)
    ws.conditional_format(f"F7:F{tr - 1}", {"type": "data_bar", "bar_color": "#9DC3E6", "bar_solid": True})
    ws.conditional_format(f"G7:G{tr - 1}", {"type": "2_color_scale", "min_color": "#FFFFFF", "max_color": "#F4B183"})
    c10 = chart("bar", "Hours by reason", 760, 330)
    c10.add_series({"name": "Hours", "categories": f"=Reasons!$B$7:$B${tr - 1}", "values": f"=Reasons!$F$7:$F${tr - 1}", "fill": {"color": BLUE}, "gap": 40, "data_labels": {"value": True, "num_format": INT, "font": {"name": "Calibri", "size": 9}}})
    c10.set_y_axis({**axis, "reverse": True})
    c10.set_x_axis({**axis, "major_gridlines": grid, "num_format": INT})
    c10.set_legend({"none": True})
    ws.insert_chart(tr + 2, 1, c10)
    ws.freeze_panes(6, 2)

    # ---------------------------------------------------------------- explore (pivots are added afterwards)
    ws = S["Explore"]
    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 29)
    ws.set_column("C:N", 10)
    ws.set_row(1, 30)
    ws.write("B2", "Explore the calls", h1)
    ws.merge_range("B3:N3", "Two pivot tables. Click a slicer to filter, or drag fields from the list to ask your own question. If Excel opened this in Protected View, choose Enable Editing first.", soft)

    # ---------------------------------------------------------------- definitions
    ws = S["Definitions"]
    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 30)
    ws.set_column("C:C", 56)
    ws.set_column("D:D", 52)
    ws.set_column("E:E", 34)
    ws.write("B2", "What each measure means", h1)
    for j, t in enumerate(("Measure", "In plain words", "How it is worked out", "Closest name in Amazon Connect")):
        ws.write(3, 1 + j, t, headl)
    defs = [
        ("Calls", "People who called and reached the line.", "Inbound contacts on the main line, after duplicates and test calls are removed", "Contacts queued"),
        ("Forecast", "Calls we expected, locked three weeks ahead.", "Same week last year x growth over the latest three weeks known at the time, spread by day and half hour", "Forecasted contacts"),
        ("Daily forecast error", "How far off we were on a typical day, ignoring direction.", "Sum of daily misses / calls", ""),
        ("Answered within 5 minutes", "Of calls answered from the line, the share picked up within 5 minutes.", "Answered with a wait of 300 seconds or less / answered", "Service level 300"),
        ("Average hold", "How long callers held before a person picked up.", "Total hold before answer / answered. Callbacks are separate", "Average queue answer time"),
        ("Average wait for a callback", "Time from asking for a callback to getting it, nights included.", "Callback answered minus original call, averaged", "Average queue answer time, callback contacts"),
        ("Callers who hung up", "Left before anyone answered and did not ask for a callback.", "Hung up / calls", "Abandonment rate"),
        ("Handle time", "Talking, holding and wrap up for one call.", "(Talk + hold + after call work) / calls handled", "Average handle time"),
        ("Occupancy", "Share of phone time spent on calls.", "Handle hours / hours on the phones", "Occupancy"),
        ("Calls handled per phone hour", "Productivity. Read it next to quality and handle time.", "Calls handled / hours on the phones", ""),
        ("Schedule adherence", "Being where the schedule says, when it says.", "1 minus late and overrun minutes / shift minutes", "Adherence"),
        ("Unplanned absence", "Sick days and no shows.", "Hours missed / hours scheduled", ""),
        ("Quality score", "Average review score out of 100: greeting, privacy check, accurate answer, courtesy, next steps.", "Points / reviews. A failed privacy check is also counted as a critical error", "Average evaluation score"),
        ("Caller rating", "Answer to the survey after the call, 1 to 5.", "Rating points / ratings", ""),
        ("Repeat calls within 7 days", "The same person calling again within a week.", "Calls with an earlier call from the same person in the past 7 days / calls", ""),
        ("Hours short", "Hours callers needed minus hours people were on the phones.", "Calls x handle time, minus phone hours. The causes always add up to the total", ""),
    ]
    for i, d in enumerate(defs):
        for j, v in enumerate(d):
            ws.write(4 + i, 1 + j, v, f(text_wrap=True, valign="top", bold=j == 0, **line))
        ws.set_row(4 + i, 32)
    ws.freeze_panes(4, 2)

    # ---------------------------------------------------------------- checks
    ws = S["Checks"]
    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 74)
    ws.set_column("C:C", 14)
    ws.write("B2", "Checks", h1)
    ws.write("B3", "SQL runs the first twelve before this file is built. The rest are live formulas.", soft)
    ws.write(4, 1, "Check", headl)
    ws.write(4, 2, "Result", head)
    r = 5
    for name, passed in con.execute("select name, passed from checks order by number").fetchall():
        ws.write(r, 1, name, f(**line))
        ws.write(r, 2, "Pass" if passed else "Fail", f(align="center", **line))
        r += 1
    live = [("Calls by day in this file add up to calls by month", f"SUM({D['calls']})=SUM({M['calls']})"), ("Calls by half hour add up to calls by day", f"SUM({H['calls']})=SUM({D['calls']})"),
            ("Calls by reason add up to calls by month", f"SUM({Q['calls']})=SUM({M['calls']})"), ("The pivot table source has every call", f"SUM({C['calls']})=SUM({M['calls']})"),
            ("Scorecards add up to calls handled", f"SUM({P['calls_handled']})=SUM({M['handled']})"), ("Causes of being short add up on the Summary sheet", f"ABS(Summary!C34-INDEX({M['hours_short']},month_row))<1")]
    for name, formula in live:
        ws.write(r, 1, name, f(**line))
        ws.write_formula(r, 2, f'=IF({formula},"Pass","Fail")', f(align="center", **line))
        r += 1
    for word, color, fill in (("Pass", GOOD, "#DDF1E6"), ("Fail", BAD, "#FBDDDA")):
        ws.conditional_format(f"C6:C{r}", {"type": "cell", "criteria": "==", "value": f'"{word}"', "format": wb.add_format({"font_color": color, "bg_color": fill, "bold": True})})
    raw, kept = con.execute("select (select count(*) from raw_contacts), (select count(*) from contacts)").fetchone()
    ws.write(r + 1, 1, f"{raw:,} raw rows came in. {kept:,} were used. The rest were set aside with a reason:", text)
    for i, (reason, n) in enumerate(con.execute("select reject_reason, count(*) from rejected_contacts group by 1 order by 2 desc").fetchall()):
        ws.write(r + 2 + i, 1, "   " + reason, f(**line))
        ws.write(r + 2 + i, 2, n, f(num_format=INT, **line))

    # ---------------------------------------------------------------- start here
    ws = S["Start here"]
    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 22)
    ws.set_column("C:C", 92)
    ws.set_row(1, 34)
    ws.write("B2", title, f(bold=True, font_size=22, font_color=NAVY))
    first, lastd = drows[0][0], drows[-1][0]
    ws.merge_range("B3:C3", f"Daily, weekly and monthly results for a contact center, {first:%B} {first.day}, {first.year} to {lastd:%B} {lastd.day}, {lastd.year}. Built by Tyler Maire with SQL and Python.", f(font_size=12, text_wrap=True))
    ws.set_row(2, 32)
    ws.write("B5", "How to use it", h2)
    steps = ["Yellow cells are yours to change. Everything else is worked out for you.", "Open Summary and pick a month. Read the two sentences at the top, then the statuses.",
             "Red or yellow status? Look at Where the hours went, then open Daily or Weekly to find the days behind it.", "Open People before a one to one. Check the Note column before you draw a conclusion.",
             "Open Reasons to see which calls the phone menu could finish, and what that would free up."]
    for i, s in enumerate(steps):
        ws.write(5 + i, 1, f"Step {i + 1}", f(bold=True, font_color=BLUE, align="left"))
        ws.write(5 + i, 2, s, wrap)
    ws.write("B12", "What is in here", h2)
    what = [("Summary", "One month at a glance: results, targets, and why the team was short of hours."), ("Daily", "One day by half hour, against forecast."), ("Weekly", "One week by day, against the week before."),
            ("Monthly", "Every month side by side, colored by target."), ("People", "Productivity, quality and attendance for each person."), ("Reasons", "What people call about, and a what if for the phone menu."),
            ("Explore", "Pivot tables with slicers for your own questions."), ("Targets", "Goals behind every status. Change them here."), ("Definitions", "What each measure means and how it is worked out."), ("Checks", "Proof that the numbers add up.")]
    for i, (n, d) in enumerate(what):
        ws.write_url(12 + i, 1, f"internal:'{n}'!A1", f(font_color=BLUE, underline=1), n)
        ws.write(12 + i, 2, d, wrap)
    ws.write("B24", "About the data", h2)
    ws.merge_range("B25:C26", note, wrap)
    ws.set_row(24, 15.5 * -(-len(note) // 112) - 14)  # room for however long the note is
    ws.set_row(25, 18)

    for n in names[:11]:
        S[n].set_landscape()
        S[n].fit_to_pages(1, 0)
        S[n].set_paper(1)
        if flag:
            S[n].write("B1", flag, f(font_size=10, font_color=GREY))
            S[n].set_footer("&L&9" + flag + "&R&9Page &P of &N")
    S["Start here"].activate()
    wb.close()
    return {"rows_calls": nc, "rows_half": nh, "months": months}


if __name__ == "__main__":
    con = duckdb.connect(os.path.join(ROOT, "output", "contact_center.duckdb"), read_only=True)
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "output", "base.xlsx")
    print(build(con, out))
