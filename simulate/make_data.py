"""Creates the raw files a contact center's phone and workforce systems would export.

Weekly call volume, handle time and opening hours follow the published reports
of a state health insurance marketplace. Everything else is simulated: waits,
single calls, people, staffing, quality and attendance. No real caller or
employee is in this data.

Writes data/raw/*.parquet. Takes about ten seconds.
"""
import csv
import datetime as dt
import heapq
import json
import math
import os
import sys
from zoneinfo import ZoneInfo

import duckdb
import numpy as np
import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from calendar_days import WEEKDAY_SIZE, open_days          # noqa: E402
from engine import DEFAULTS, simulate_day, shape_for        # noqa: E402

PUBLISHED = os.path.join(HERE, "..", "data", "published")
RAW = os.path.join(HERE, "..", "data", "raw")
FIRST, LAST = dt.date(2025, 11, 2), dt.date(2026, 9, 30)
LOCAL, UTC = ZoneInfo("America/Chicago"), ZoneInfo("UTC")
R = np.random.default_rng(20260928)

# reason, share of calls, average minutes, chance the same person calls again within a week
REASONS = [
    ("Medicaid or county question", .150, 10.0, .20), ("Status check", .130, 8.5, .34), ("Update an application", .105, 19.0, .20),
    ("Enroll in a plan", .100, 24.0, .15), ("Account access or password", .090, 10.0, .16), ("Document verification", .090, 15.5, .30),
    ("Income or household change", .080, 20.5, .18), ("How to apply", .080, 22.0, .13), ("Payment or billing", .055, 11.5, .20),
    ("Cancel or change a plan", .050, 17.0, .12), ("Tax form", .020, 8.5, .14), ("Something else", .050, 16.0, .12)]
NAMES = [r[0] for r in REASONS]


def save(frame, name):
    duckdb.sql("select * from frame").write_parquet(os.path.join(RAW, name + ".parquet"), compression="zstd")


def rows(name):
    with open(os.path.join(PUBLISHED, name), newline="") as f:
        return list(csv.DictReader(f))


def reason_mix(month):
    s = np.array([r[1] for r in REASONS])
    if month in (11, 12, 1):
        s[NAMES.index("Enroll in a plan")] *= 1.35
        s[NAMES.index("How to apply")] *= 1.15
    if month in (1, 2, 3):
        s[NAMES.index("Tax form")] *= 4.0
    if month in (6, 7, 8, 9):
        s[NAMES.index("Document verification")] *= 1.45
        s[NAMES.index("Enroll in a plan")] *= .65
    return s / s.sum()


def build_roster():
    people = []

    def add(n, employment, start, end):
        for _ in range(n):
            people.append({"username": f"A{len(people) + 101}", "employment_type": employment, "hire_date": start(), "end_date": end(),
                           "speed": float(np.exp(R.normal(0, .13))), "quality": float(np.clip(R.normal(88, 4.5), 74, 97)),
                           "absence": float(np.clip(R.gamma(6, 1 / 6), .35, 2.4)), "punctual": float(np.clip(R.beta(30, 2.0), .80, .99))})
    day = lambda a, b: a + dt.timedelta(int(R.integers(0, (b - a).days + 1)))
    never = lambda: None
    add(66, "Permanent", lambda: day(dt.date(2017, 3, 1), dt.date(2025, 6, 30)), never)
    add(9, "Permanent", lambda: day(dt.date(2019, 3, 1), dt.date(2025, 6, 30)), lambda: day(dt.date(2026, 1, 20), dt.date(2026, 8, 15)))
    add(18, "Permanent", lambda: dt.date(2025, 9, 15), never)
    add(30, "Temporary", lambda: dt.date(2025, 10, 20), lambda: day(dt.date(2026, 1, 20), dt.date(2026, 1, 30)))
    add(20, "Temporary", lambda: dt.date(2025, 12, 3), lambda: day(dt.date(2026, 1, 20), dt.date(2026, 1, 30)))
    add(14, "Permanent", lambda: day(dt.date(2026, 3, 2), dt.date(2026, 7, 13)), never)
    teams = [f"Team {i}" for i in range(1, 11)]
    for i, p in enumerate(people):
        p["team"] = teams[i % 10]
        p["supervisor"] = f"S{(i % 10) + 1:02d}"
    return people


def main():
    os.makedirs(RAW, exist_ok=True)
    hours = json.load(open(os.path.join(PUBLISHED, "hours.json")))
    fitted = {w["week_start"]: w["team"] for w in json.load(open(os.path.join(PUBLISHED, "model_check.json")))["weeks"]}
    roster = build_roster()
    by_name = {p["username"]: p for p in roster}
    calls, schedule, activity, attendance, calendar = [], [], [], [], []
    owed, seed, last_date, calls_before = [], 1, None, []
    settings = dict(DEFAULTS)

    for w in rows("history_weeks.csv"):
        start = dt.date.fromisoformat(w["week_start"])
        if start + dt.timedelta(6) < FIRST or start > LAST:
            continue
        days = open_days(w["week_start"], float(w["calls"]), hours["hours"], hours["busier_days"])
        active = [p for p in roster if p["hire_date"] <= start + dt.timedelta(1) and (p["end_date"] is None or p["end_date"] > start)]
        # people on the phone schedule this week: enough that, after absences, the simulated wait matches the published one
        want = min(len(active), round(fitted[w["week_start"]] / (.88 * .945)))
        order = sorted(active, key=lambda p: (p["employment_type"] != "Temporary", R.random()))
        phones = order[:want]
        level = .12 / np.mean([.12 * p["absence"] for p in phones])
        for d in days:
            date = dt.date.fromisoformat(d["date"])
            if not FIRST <= date <= LAST:
                if date > LAST:                            # the plan covers whole weeks, so keep the last few open days
                    calendar.append((date, start, d["open"], d["close"], d["weekend"], 0, False))
                continue
            on = phones if not d["weekend"] else [phones[i] for i in sorted(R.choice(len(phones), want // 2, replace=False))]
            length = d["close"] - d["open"]
            late6, late8 = (.20, .25) if length >= 720 else (.35, 0) if length >= 600 else (0, 0)
            n8, n6 = round(len(on) * late8), round(len(on) * late6)
            shift_order = list(R.permutation(len(on)))
            working, info = [], []
            for rank, idx in enumerate(shift_order):
                p = on[idx]
                begin = d["open"] if d["weekend"] else 720 if rank < n8 else 600 if rank < n8 + n6 else d["open"]
                finish = d["close"] + 15 if d["weekend"] else begin + 495
                paid = finish - begin - (0 if d["weekend"] else 30)
                schedule.append((date, p["username"], begin, finish, paid))
                chance = .12 * p["absence"] * level * (.35 if d["weekend"] else 1.0)
                if R.random() < chance:
                    kind = R.choice(["Sick", "Vacation", "Training", "No show"], p=[.42, .34, .20, .04])
                    attendance.append((date, p["username"], str(kind), paid))
                    continue
                late = int(R.integers(4, 35)) if R.random() < .05 + (1 - p["punctual"]) * .6 else 0
                over = float(np.clip(R.normal((1 - p["punctual"]) * 4.6, .12), 0, 1.4))       # breaks run long
                if late:
                    attendance.append((date, p["username"], "Late", late))
                if d["weekend"]:
                    offs = [(begin + 60 + R.random() * (length - 120), 15)]
                else:
                    lunch = begin + (.31 + .38 * ((rank * .6180339887) % 1)) * 480
                    offs = [(begin + 75 + R.random() * 60, 15), (lunch, 30), (lunch + 90 + R.random() * 50, 15), (begin + 20 + R.random() * 400, 20)]
                offs = sorted((t, m * (1 + over)) for t, m in offs)
                weeks_in = (date - p["hire_date"]).days / 7
                learning = 1 + .38 * math.exp(-weeks_in / 5)
                working.append([begin + late, finish, offs, 0, p["speed"] * learning])
                planned_off = sum(m for _, m in offs) / (1 + over)
                info.append((p["username"], begin, finish, paid, late, over * planned_off, planned_off))
            mean_slow = np.mean([x[4] for x in working])
            for x in working:
                x[4] /= mean_slow                          # keep the published average handle time
            if last_date:
                gap = 1440 * (date - last_date).days
                owed = [(t - gap, extra) for t, extra in owed]
            last_date = date
            settings.update(aht=float(w["handle_min"]), agents=len(working), out=0)
            log = {"calls": [], "people": lambda _day, _people, working=working: working}
            surprise = float(R.normal(0, 1))
            seed += 1
            totals, slots, owed, _ = simulate_day({**d, "name": d["date"]}, settings, seed, owed, log, surprise)
            calls += log["calls"]
            calendar.append((date, start, d["open"], d["close"], d["weekend"], len(on), True))
            for c in log["calls"]:
                if c[5]:
                    c[5] = min(c[5], 110.0)                # nobody is on one call for more than two hours
            done_at = [0.0] * len(info)                    # some people stay late to finish callers who are holding
            for c in served_today(log["calls"], calls_before, d["date"]):
                done_at[c[4]] = max(done_at[c[4]], c[3] + c[5])
            for (name, begin, finish, paid, late, overrun, planned_off), end in zip(info, done_at):
                activity.append([date, name, begin, finish, paid, late, overrun, planned_off, max(0.0, end - finish)])
            calls_before = [c for c in log["calls"] + calls_before if c[6] and c[3] is None]
            # callbacks answered today may belong to an earlier day's caller, so the person is looked up by day
            day_people[date.isoformat()] = [x[0] for x in info]
    write(calls, schedule, activity, attendance, calendar, roster)


day_people = {}


def served_today(today, earlier, date):
    """Calls a person finished today, including callbacks owed from earlier days."""
    return [c for c in today + earlier if c[3] is not None and c[4] is not None and c[7] == date]


def write(calls, schedule, activity, attendance, calendar, roster):
    n = len(calls)
    c = calls
    base = {}

    def stamp(date, minutes):
        if date not in base:
            y, m, d = map(int, date.split("-"))
            # count from noon, so the day the clocks change is still right
            base[date] = dt.datetime(y, m, d, 12, tzinfo=LOCAL).timestamp() - 12 * 3600
        return base[date] + minutes * 60

    t_in = np.array([stamp(x[0], x[1]) for x in c])
    outcome = np.array([x[2] for x in c])
    asked = np.array([x[6] for x in c])
    t_ans = np.array([np.nan if x[3] is None else stamp(x[7] if x[6] else x[0], x[3]) for x in c])
    talk = np.array([np.nan if x[5] is None else x[5] for x in c])
    who = [None if x[4] is None else day_people[x[7] if x[6] else x[0]][x[4]] for x in c]
    month = np.array([int(x[0][5:7]) for x in c])
    order = np.argsort(t_in, kind="stable")
    t_in, outcome, asked, t_ans, talk, month = (a[order] for a in (t_in, outcome, asked, t_ans, talk, month))
    who = [who[i] for i in order]

    # reason: longer calls are more likely to be the slower topics, so average handle time by topic makes sense
    cv, means = .62, np.array([r[2] for r in REASONS])
    s = math.sqrt(math.log(1 + cv * cv))
    mu = np.log(means) - s * s / 2
    reason = np.empty(n, int)
    for m in np.unique(month):
        idx = np.where(month == m)[0]
        mix = reason_mix(m)
        h = talk[idx]
        like = np.exp(-((np.log(np.where(np.isnan(h), 1, np.maximum(h, .3)))[:, None] - mu) ** 2) / (2 * s * s))
        like[np.isnan(h)] = 1
        p = like * mix
        p /= p.sum(1, keepdims=True)
        reason[idx] = (p.cumsum(1) < R.random(len(idx))[:, None]).sum(1).clip(0, len(REASONS) - 1)

    # customers: some people call again within a week, more often after hanging up or an unfinished topic
    customer, again, next_id = np.empty(n, int), [], 100001
    p_again = np.array([r[3] for r in REASONS])
    u = R.random((n, 3))
    for i in range(n):
        if again and again[0][0] <= t_in[i] and u[i, 0] < .93:
            _, person, topic = heapq.heappop(again)
            customer[i] = person
            if u[i, 1] < .8 and np.isnan(talk[i]):
                reason[i] = topic
        else:
            customer[i] = next_id
            next_id += 1
        chance = .42 if outcome[i] == 4 else p_again[reason[i]]
        if u[i, 2] < chance:
            heapq.heappush(again, (t_in[i] + 86400 * float(R.gamma(1.6, 1.3)), int(customer[i]), int(reason[i])))
        while again and again[0][0] < t_in[i] - 3 * 86400:
            heapq.heappop(again)

    lang = R.choice(["English", "Spanish", "Other"], n, p=[.885, .055, .06])
    menu_s = np.round(R.gamma(6, 9, n)).astype(int) + 12
    ids = [f"{a:08x}-{b:04x}" for a, b in zip(R.integers(0, 2 ** 32, n), R.integers(0, 2 ** 16, n))]
    cb_ids = [f"{a:08x}-{b:04x}" for a, b in zip(R.integers(0, 2 ** 32, n), R.integers(0, 2 ** 16, n))]
    acw = np.clip(R.beta(3.2, 17, n), .02, .5)
    held = np.where(R.random(n) < .28, R.uniform(.06, .26, n), 0)
    handle_s = np.round(talk * 60)
    acw_s, hold_s = np.round(handle_s * acw), np.round(handle_s * (1 - acw) * held)
    talk_s = handle_s - acw_s - hold_s

    def utc(x):
        return pd.to_datetime(np.floor(x), unit="s")

    rec = []
    answered = outcome == 2
    gone = (outcome == 4)
    cb = asked == 1
    end = np.where(answered, t_ans + talk_s + hold_s, np.where(gone, np.where(np.isnan(t_ans), t_in + 30, t_ans), np.where(cb, t_in + 35, t_in)))
    first = pd.DataFrame({
        "contact_id": ids, "previous_contact_id": None, "channel": "VOICE", "initiation_method": "INBOUND",
        "initiation_ts": utc(t_in - menu_s), "enqueue_ts": utc(t_in), "dequeue_ts": utc(np.where(answered, t_ans, end)),
        "queue_name": "Main line", "agent_username": [w if a else None for w, a in zip(who, answered)],
        "connected_to_agent_ts": utc(np.where(answered, t_ans, np.nan)),
        "interaction_s": np.where(answered, talk_s, np.nan), "hold_s": np.where(answered, hold_s, np.nan), "after_call_s": np.where(answered, acw_s, np.nan),
        "disconnect_ts": utc(end),
        "disconnect_reason": np.where(cb, "CALLBACK_REQUESTED", np.where(answered, np.where(R.random(n) < .55, "CUSTOMER_DISCONNECT", "AGENT_DISCONNECT"), "CUSTOMER_DISCONNECT")),
        "customer_key": customer, "contact_reason": [NAMES[r] for r in reason], "language": lang})
    k = np.where(cb & ~np.isnan(t_ans))[0]
    ok = outcome[k] == 3
    dial = np.round(R.uniform(8, 25, len(k)))
    back = pd.DataFrame({
        "contact_id": [cb_ids[i] for i in k], "previous_contact_id": [ids[i] for i in k], "channel": "VOICE", "initiation_method": "CALLBACK",
        "initiation_ts": utc(t_in[k] + 35), "enqueue_ts": utc(t_in[k] + 35), "dequeue_ts": utc(np.maximum(t_ans[k], t_in[k] + 36)),
        "queue_name": "Main line", "agent_username": [who[i] for i in k],
        "connected_to_agent_ts": utc(np.maximum(t_ans[k], t_in[k] + 36)),
        "interaction_s": np.where(ok, talk_s[k], 0), "hold_s": np.where(ok, hold_s[k], 0), "after_call_s": np.where(ok, acw_s[k], 20),
        "disconnect_ts": utc(np.maximum(t_ans[k], t_in[k] + 36) + dial + np.where(ok, talk_s[k] + hold_s[k], 20)),
        "disconnect_reason": np.where(ok, np.where(R.random(len(k)) < .55, "CUSTOMER_DISCONNECT", "AGENT_DISCONNECT"), "CUSTOMER_NEVER_ANSWERED"),
        "customer_key": customer[k], "contact_reason": [NAMES[reason[i]] for i in k], "language": lang[k]})
    contacts = pd.concat([first, back], ignore_index=True)
    good = contacts.copy()

    # the kinds of mess a real export has, so the SQL checks have something to catch
    m = len(contacts)
    blank = R.random(m) < .024
    contacts.loc[blank, "contact_reason"] = None
    odd = R.random(m) < .012
    contacts.loc[odd, "agent_username"] = contacts.loc[odd, "agent_username"].str.lower() + " "
    neg = R.choice(np.where(contacts["agent_username"].notna())[0], 64, replace=False)
    contacts.loc[neg, "dequeue_ts"] = contacts.loc[neg, "enqueue_ts"] - pd.to_timedelta(R.integers(2, 40, 64), unit="s")
    tests = contacts.sample(140, random_state=4).copy()
    tests["contact_id"] = [f"test{i:04d}-0000" for i in range(140)]
    tests["previous_contact_id"], tests["queue_name"], tests["customer_key"] = None, "Test line", 0
    dup = contacts.sample(418, random_state=7)
    contacts = pd.concat([contacts, tests, dup], ignore_index=True).sort_values("initiation_ts", kind="stable").reset_index(drop=True)
    for col in ("interaction_s", "hold_s", "after_call_s"):
        contacts[col] = contacts[col].astype("Int32")
    contacts["customer_key"] = contacts["customer_key"].astype("int32")
    contacts.pipe(save, "contact_records")

    # quality reviews: about four a month for each person, never a callback that failed
    done = good[good["agent_username"].notna() & (good["interaction_s"] > 60)][["contact_id", "agent_username", "connected_to_agent_ts", "interaction_s", "contact_reason"]].copy()
    done["month"] = done["connected_to_agent_ts"].dt.tz_localize("UTC").dt.tz_convert("America/Chicago").dt.strftime("%Y-%m")
    pick = done.groupby(["agent_username", "month"], group_keys=False)[done.columns.tolist()].apply(lambda g: g.sample(min(len(g), 4), random_state=11))
    q = {p["username"]: p for p in roster}
    ev = []
    for r in pick.itertuples():
        p = q[r.agent_username]
        weeks_in = max(0, (r.connected_to_agent_ts.date() - p["hire_date"]).days / 7)
        ability = p["quality"] - 9 * math.exp(-weeks_in / 7)
        hard = -2.5 if r.contact_reason in ("Income or household change", "Document verification", "Enroll in a plan") else 0
        z = ability + hard + R.normal(0, 6.5)
        parts = {}
        for name, top, wobble in (("greeting", 10, .8), ("privacy_check", 20, 1.2), ("accurate_answer", 35, 3.2), ("courtesy", 15, 1.2), ("next_steps", 20, 2.0)):
            parts[name] = float(np.clip(round(top * z / 100 + R.normal(0, wobble)), 0, top))
        failed = R.random() < .012 + max(0, 84 - ability) * .004
        if failed:
            parts["privacy_check"] = 0.0
        ev.append((r.contact_id, r.agent_username, p["supervisor"], r.connected_to_agent_ts + pd.Timedelta(days=int(R.integers(1, 9))), *parts.values(), failed))
    pd.DataFrame(ev, columns=["contact_id", "agent_username", "reviewer", "submitted_ts", "greeting", "privacy_check", "accurate_answer", "courtesy", "next_steps", "critical_error"]).sort_values("submitted_ts").pipe(save, "quality_reviews")

    # surveys: one in two answered callers is asked, about one in seven replies
    wait = pd.Series(np.where(answered, (t_ans - t_in) / 60, np.nan))
    seen = pd.Series(customer).duplicated()
    a = np.where(answered | (cb & (outcome == 3)))[0]
    sent = a[R.random(len(a)) < .5]
    reply = sent[R.random(len(sent)) < .145]
    w_ = np.where(cb[reply], np.minimum((t_ans[reply] - t_in[reply]) / 60 * .25, 60), wait.values[reply])
    score = 4.55 - .012 * np.minimum(w_, 80) - .45 * seen.values[reply] + R.normal(0, .75, len(reply)) + np.array([(q[who[i]]["quality"] - 88) * .03 for i in reply])
    pd.DataFrame({"contact_id": [cb_ids[i] if cb[i] else ids[i] for i in reply], "rating": np.clip(np.round(score), 1, 5).astype(int)}).pipe(save, "surveys")

    people = pd.DataFrame(roster)[["username", "team", "supervisor", "employment_type", "hire_date", "end_date"]]
    people.pipe(save, "agents")
    pd.DataFrame(schedule, columns=["work_date", "username", "shift_start_min", "shift_end_min", "paid_min"]).pipe(save, "schedule")
    pd.DataFrame(attendance, columns=["work_date", "username", "event_type", "minutes"]).pipe(save, "attendance")
    act = pd.DataFrame(activity, columns=["work_date", "username", "shift_start_min", "shift_end_min", "paid_min", "late_min", "break_overrun_min", "planned_off_phone_min", "overtime_min"])
    act["off_schedule_min"] = (act["late_min"] + act["break_overrun_min"]).round(1)
    act["on_phone_min"] = (act["shift_end_min"] - act["shift_start_min"] - act["planned_off_phone_min"] - act["off_schedule_min"] + act["overtime_min"]).round(1)
    act["overtime_min"] = act["overtime_min"].round(1)
    act[["work_date", "username", "on_phone_min", "off_schedule_min", "planned_off_phone_min", "overtime_min"]].pipe(save, "agent_activity")
    pd.DataFrame(calendar, columns=["work_date", "week_start", "open_min", "close_min", "weekend", "people_scheduled", "has_data"]).pipe(save, "calendar")
    print("contacts", len(contacts), "| callers", n, "| reviews", len(ev), "| surveys", len(reply), "| people", len(roster), "| schedule rows", len(schedule))
    for f in sorted(os.listdir(RAW)):
        print(f"{f:28s}{os.path.getsize(os.path.join(RAW, f)) / 1e6:8.2f} MB")


if __name__ == "__main__":
    main()
