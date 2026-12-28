-- 08 Scorecards
-- One row per person per month: productivity, quality and attendance side by side.
-- Small samples are flagged. Two reviews are not enough to judge anyone.

create or replace table people_months as
with work as (
    select agent_username, date_trunc('month', work_date)::date as month,
           count(*) as calls_handled, sum(handle_s) as handle_s, sum(after_call_s) as after_call_s,
           count(*) filter (outcome = 'Called back') as callbacks_made
    from calls where helped group by 1, 2
),
phones as (
    select username as agent_username, date_trunc('month', work_date)::date as month,
           count(*) as days_worked, sum(on_phone_min) / 60.0 as phone_hours,
           1 - sum(off_schedule_min) / sum(on_phone_min - overtime_min + off_schedule_min + planned_off_phone_min) as adherence
    from agent_activity group by 1, 2
),
away as (
    select username as agent_username, date_trunc('month', work_date)::date as month,
           count(*) filter (event_type in ('Sick', 'No show')) as unplanned_days_out,
           count(*) filter (event_type = 'Late') as times_late
    from attendance group by 1, 2
),
listed as (
    select username as agent_username, date_trunc('month', work_date)::date as month, count(*) as days_scheduled
    from schedule group by 1, 2
),
review as (
    select q.agent_username, date_trunc('month', c.answered_at)::date as month, count(*) as reviews,
           avg(greeting + privacy_check + accurate_answer + courtesy + next_steps) as quality,
           count(*) filter (critical_error) as critical_errors
    from quality_reviews q join contacts c using (contact_id) group by 1, 2
),
rating as (
    select c.agent_username, date_trunc('month', c.answered_at)::date as month, count(*) as ratings, avg(rating) as satisfaction
    from surveys s join contacts c using (contact_id) group by 1, 2
)
select
    l.month,
    l.agent_username,
    a.team,
    a.supervisor,
    a.employment_type,
    date_diff('week', a.hire_date, (l.month + interval 1 month)::date) as weeks_employed,
    l.days_scheduled,
    coalesce(p.days_worked, 0)                                  as days_worked,
    coalesce(w.calls_handled, 0)                                as calls_handled,
    p.phone_hours,
    w.calls_handled / nullif(p.phone_hours, 0)                  as calls_per_phone_hour,
    w.handle_s / nullif(w.calls_handled, 0) / 60.0              as handle_min,
    w.after_call_s / nullif(w.handle_s, 0)                      as after_call_share,
    p.adherence,
    coalesce(y.unplanned_days_out, 0)                           as unplanned_days_out,
    coalesce(y.times_late, 0)                                   as times_late,
    v.quality,
    coalesce(v.reviews, 0)                                      as reviews,
    coalesce(v.critical_errors, 0)                              as critical_errors,
    r.satisfaction,
    coalesce(r.ratings, 0)                                      as ratings,
    rank() over (partition by l.month order by w.calls_handled / nullif(p.phone_hours, 0) desc nulls last) as productivity_rank,
    w.calls_handled >= 60 and coalesce(v.reviews, 0) >= 3       as enough_data
from listed l
join agents a       on a.username = l.agent_username
left join work w    on w.agent_username = l.agent_username and w.month = l.month
left join phones p  on p.agent_username = l.agent_username and p.month = l.month
left join away y    on y.agent_username = l.agent_username and y.month = l.month
left join review v  on v.agent_username = l.agent_username and v.month = l.month
left join rating r  on r.agent_username = l.agent_username and r.month = l.month;
