"""Adds two pivot tables and three slicers to the Explore sheet.

Excelize creates the parts and links them. This file then fills them in the way Excel saves them:
the field values, every record, and the totals in the cells. That way the sheet is complete the moment
it opens, in Protected View too, and the slicers work without a refresh.
"""
import os
import re
import shutil
import zipfile
from xml.sax.saxutils import escape

import excelize
from excelize import PivotTableField, PivotTableOptions, SlicerOptions

MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
REL = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]


def letter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def cache_xml(table, heads, rows, orders, pivot_cache_id):
    """The list of values for each field, and one record per row."""
    fields, codes = "", []
    for j, h in enumerate(heads):
        vals = [r[j] for r in rows]
        if h in orders:
            items = orders[h]
            codes.append({v: i for i, v in enumerate(items)})
            fields += f'<cacheField name="{h}" numFmtId="0"><sharedItems count="{len(items)}">' + "".join(f'<s v="{escape(str(v))}"/>' for v in items) + "</sharedItems></cacheField>"
        elif hasattr(vals[0], "year"):
            codes.append("date")
            fields += (f'<cacheField name="{h}" numFmtId="14"><sharedItems containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" '
                       f'minDate="{min(vals):%Y-%m-%d}T00:00:00" maxDate="{max(vals):%Y-%m-%d}T00:00:00"/></cacheField>')
        elif isinstance(vals[0], str):
            items = sorted(set(vals))
            codes.append({v: i for i, v in enumerate(items)})
            fields += f'<cacheField name="{h}" numFmtId="0"><sharedItems count="{len(items)}">' + "".join(f'<s v="{escape(v)}"/>' for v in items) + "</sharedItems></cacheField>"
        else:
            whole = all(float(v).is_integer() for v in vals)
            codes.append("number")
            fields += (f'<cacheField name="{h}" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" '
                       + ('containsInteger="1" ' if whole else "") + f'minValue="{min(vals):g}" maxValue="{max(vals):g}"/></cacheField>')
    ext = (f'<extLst><ext uri="{{725AE2AE-9491-48be-B2B4-4EB974FC3084}}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
           f'<x14:pivotCacheDefinition pivotCacheId="{pivot_cache_id}"/></ext></extLst>')
    definition = (f'{HEAD}<pivotCacheDefinition {MAIN} {REL} r:id="rId1" refreshedBy="Tyler Maire" refreshedDate="46384" createdVersion="8" refreshedVersion="8" minRefreshableVersion="3" recordCount="{len(rows)}">'
                  f'<cacheSource type="worksheet"><worksheetSource name="{table}"/></cacheSource><cacheFields count="{len(heads)}">{fields}</cacheFields>{ext}</pivotCacheDefinition>')
    out = []
    for r in rows:
        cells = ""
        for v, c in zip(r, codes):
            cells += f'<x v="{c[v]}"/>' if isinstance(c, dict) else f'<d v="{v:%Y-%m-%d}T00:00:00"/>' if c == "date" else f'<n v="{v:.10g}"/>'
        out.append(f"<r>{cells}</r>")
    records = f'{HEAD}<pivotCacheRecords {MAIN} {REL} count="{len(rows)}">{"".join(out)}</pivotCacheRecords>'
    return definition, records


def table_xml(name, cache_id, ref, heads, orders, row, column, value, caption, average, fmt, row_title, col_title):
    def items(h):
        n = len(orders[h])
        return f'<items count="{n + 1}">' + "".join(f'<item x="{i}"/>' for i in range(n)) + '<item t="default"/></items>'
    fields = ""
    for h in heads:
        if h == row:
            fields += f'<pivotField axis="axisRow" showAll="0">{items(h)}</pivotField>'
        elif h == column:
            fields += f'<pivotField axis="axisCol" showAll="0">{items(h)}</pivotField>'
        elif h == value:
            fields += '<pivotField dataField="1" showAll="0"/>'
        elif h in orders:
            fields += f'<pivotField showAll="0">{items(h)}</pivotField>'
        else:
            fields += '<pivotField showAll="0"/>'
    lines = lambda h: "".join("<i><x/></i>" if i == 0 else f'<i><x v="{i}"/></i>' for i in range(len(orders[h]))) + '<i t="grand"><x/></i>'
    sub = ' subtotal="average"' if average else ""
    return (f'{HEAD}<pivotTableDefinition {MAIN} name="{name}" cacheId="{cache_id}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
            f'applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="8" minRefreshableVersion="3" itemPrintTitles="1" createdVersion="8" indent="0" outline="1" outlineData="1" multipleFieldFilters="0" '
            f'rowHeaderCaption="{row_title}" colHeaderCaption="{col_title}"><location ref="{ref}" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/>'
            f'<pivotFields count="{len(heads)}">{fields}</pivotFields><rowFields count="1"><field x="{heads.index(row)}"/></rowFields><rowItems count="{len(orders[row]) + 1}">{lines(row)}</rowItems>'
            f'<colFields count="1"><field x="{heads.index(column)}"/></colFields><colItems count="{len(orders[column]) + 1}">{lines(column)}</colItems>'
            f'<dataFields count="1"><dataField name="{caption}" fld="{heads.index(value)}"{sub} baseField="0" baseItem="0" numFmtId="{fmt}"/></dataFields>'
            '<pivotTableStyleInfo name="PivotStyleMedium2" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>')


def add(con, path):
    cur = con.execute("select month, weekday, call_date, reason, outcome, calls, handle_hours, repeat_calls from pivot_source order by call_date, reason, outcome")
    h1, r1 = [d[0] for d in cur.description], cur.fetchall()
    o1 = {"month": sorted({r[0] for r in r1}), "weekday": [d for d in DAYS if d in {r[1] for r in r1}], "reason": sorted({r[3] for r in r1}),
          "outcome": [o for o in ("Answered", "Called back", "Callback missed", "Callback still owed", "Hung up") if o in {r[4] for r in r1}]}
    cur = con.execute("""select work_date as day, half_hour_min / 1440.0 as starts, round(forecast_calls, 1) as forecast_calls, calls, answered, within_5_min, hung_up, asked_callback,
        round(line_wait_s / 60.0, 1) as wait_minutes, people_answering, strftime(work_date, '%a') as weekday, strftime(work_date, '%Y-%m') as month,
        printf('%02d:%02d', cast(half_hour_min // 60 as int), cast(half_hour_min % 60 as int)) as time from half_hours order by 1, 2""")
    h2, r2 = [d[0] for d in cur.description], cur.fetchall()
    o2 = {"weekday": [d[:3] for d in DAYS if d[:3] in {r[10] for r in r2}], "month": sorted({r[11] for r in r2}), "time": sorted({r[12] for r in r2})}

    top1 = 18
    ref1 = f"B{top1}:{letter(2 + len(o1['month']) + 1)}{top1 + 1 + len(o1['reason']) + 1}"
    top2 = top1 + len(o1["reason"]) + 7
    ref2 = f"B{top2}:{letter(2 + len(o2['weekday']) + 1)}{top2 + 1 + len(o2['time']) + 1}"

    book = excelize.open_file(path)
    absolute = lambda ref: "Explore!" + ":".join("$" + re.sub(r"(\d+)", r"$\1", x) for x in ref.split(":"))
    common = dict(row_grand_totals=True, col_grand_totals=True, show_drill=True, show_row_headers=True, show_col_headers=True, show_last_column=True, pivot_table_style_name="PivotStyleMedium2")
    book.add_pivot_table(PivotTableOptions(data_range=f"data_calls!$A$1:$H${len(r1) + 1}", pivot_table_range=absolute(ref1), name="CallsByReason", rows=[PivotTableField(data="reason")], columns=[PivotTableField(data="month")],
                                           data=[PivotTableField(data="calls", name="Number of calls", subtotal="Sum")], **common))
    book.add_pivot_table(PivotTableOptions(data_range=f"data_half_hours!$A$1:$M${len(r2) + 1}", pivot_table_range=absolute(ref2), name="BusyTimes", rows=[PivotTableField(data="time")], columns=[PivotTableField(data="weekday")],
                                           data=[PivotTableField(data="calls", name="Average calls", subtotal="Average")], **common))
    for name, cell, width, caption in (("outcome", "B5", 214, "Outcome"), ("weekday", "D5", 214, "Weekday"), ("month", "G5", 300, "Month")):
        book.add_slicer("Explore", SlicerOptions(name=name, cell=cell, table_sheet="Explore", table_name="CallsByReason", caption=caption, width=width, height=196))

    whole = book.new_style(excelize.Style(num_fmt=3, font=excelize.Font(family="Calibri", size=11)))
    say = lambda cell, v: book.set_cell_value("Explore", cell, v)
    say(f"B{top1 - 2}", "Calls by reason and month")
    say(f"B{top2 - 2}", "Average calls by half hour and weekday")
    title = book.new_style(excelize.Style(font=excelize.Font(family="Calibri", size=14, bold=True, color="1B3A5C")))
    for r in (top1 - 2, top2 - 2):
        book.set_cell_style("Explore", f"B{r}", f"B{r}", title)

    def fill(top, rows_, cols_, caption, col_title, row_title, value):
        say(f"B{top}", caption), say(f"C{top}", col_title), say(f"B{top + 1}", row_title)
        for j, c in enumerate(cols_ + ["Grand Total"]):
            say(f"{letter(3 + j)}{top + 1}", c)
        for i, r in enumerate(rows_ + ["Grand Total"]):
            say(f"B{top + 2 + i}", r)
            for j, c in enumerate(cols_ + ["Grand Total"]):
                v = value(None if r == "Grand Total" else r, None if c == "Grand Total" else c)
                if v is not None:
                    say(f"{letter(3 + j)}{top + 2 + i}", v)
        book.set_cell_style("Explore", f"C{top + 2}", f"{letter(3 + len(cols_))}{top + 2 + len(rows_)}", whole)

    def total(reason, month):
        return sum(x[5] for x in r1 if (reason is None or x[3] == reason) and (month is None or x[0] == month))

    def mean(time, weekday):
        v = [x[3] for x in r2 if (time is None or x[12] == time) and (weekday is None or x[10] == weekday)]
        return sum(v) / len(v) if v else None

    fill(top1, o1["reason"], o1["month"], "Number of calls", "Month", "Reason", total)
    fill(top2, o2["time"], o2["weekday"], "Average calls", "Weekday", "Half hour from", mean)
    book.save_as(path)
    book.close()

    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as z, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        ids = {}
        for n in z.namelist():
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n):
                t = z.read(n).decode()
                ids[re.search(r' name="(\w+)" cacheId', t).group(1)] = (n, re.search(r'cacheId="(\d+)"', t).group(1))
        cache_of = {}
        for name, (n, _) in ids.items():
            rel = z.read(n.replace("pivotTables/", "pivotTables/_rels/") + ".rels").decode()
            cache_of[name] = "xl/pivotCache/" + re.search(r"pivotCacheDefinition(\d+)\.xml", rel).group(0)
        new = {}
        plan = (("CallsByReason", "Calls", h1, r1, o1, ref1, "reason", "month", "calls", "Number of calls", False, 3, "Reason", "Month", 1870321),
                ("BusyTimes", "HalfHours", h2, r2, o2, ref2, "time", "weekday", "calls", "Average calls", True, 3, "Half hour from", "Weekday", 1870322))
        for name, table, heads, rows, orders, ref, row, column, value, caption, avg, fmt, rt, ct, pid in plan:
            definition, records = cache_xml(table, heads, rows, orders, pid)
            c = cache_of[name]
            number = re.search(r"(\d+)\.xml$", c).group(1)
            new[c] = definition
            new[f"xl/pivotCache/pivotCacheRecords{number}.xml"] = records
            new[f"xl/pivotCache/_rels/pivotCacheDefinition{number}.xml.rels"] = (HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords' + number + '.xml"/></Relationships>')
            new[ids[name][0]] = table_xml(name, ids[name][1], ref, heads, orders, row, column, value, caption, avg, fmt, rt, ct)
        for n in z.namelist():
            if n.startswith("xl/slicerCaches/"):
                t = z.read(n).decode()
                field = re.search(r'sourceName="(\w+)"', t).group(1)
                items = "".join(f'<i x="{i}" s="1"/>' for i in range(len(o1[field])))
                new[n] = re.sub(r"<data>.*</data>", f'<data><tabular pivotCacheId="1870321"><items count="{len(o1[field])}">{items}</items></tabular></data>', t)
        types = z.read("[Content_Types].xml").decode()
        for n in new:
            if "pivotCacheRecords" in n and n.endswith(".xml") and n not in types:
                types = types.replace("</Types>", f'<Override PartName="/{n}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/></Types>')
        new["[Content_Types].xml"] = types
        for n in z.namelist():
            out.writestr(n, new.pop(n) if n in new else z.read(n))
        for n, text in new.items():
            out.writestr(n, text)
    shutil.move(tmp, path)
    return top1, top2, ref1, ref2
