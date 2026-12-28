-- 06 Daily, weekly and monthly results from one definition
-- Step 1 keeps only things that can be added up. Step 2 adds them up for each day, week and month.
-- Step 3 divides once, at the end. That way a monthly average is never an average of daily averages.

create or replace table day_facts as
with by_call_date as (
    select
        call_date as d,
        count(*)                                                        as calls,
        count(*) filter (outcome = 'Answered')                          as answered,
        count(*) filter (within_5_min)                                  as within_5_min,
        count(*) filter (outcome = 'Called back')                       as called_back,
        count(*) filter (outcome = 'Callback missed')                   as callback_missed,
        count(*) filter (outcome = 'Callback still owed')               as callback_owed,
        count(*) filter (outcome = 'Hung up')                           as hung_up,
        count(*) filter (is_repeat)                                     as repeat_calls,
        sum(line_wait_s) filter (outcome = 'Answered')                  as line_wait_s,
        sum(callback_wait_s) filter (outcome = 'Called back')           as callback_wait_s
    from calls group by 1
),
by_work_date as (
    select work_date as d, count(*) as handled, sum(handle_s) as handle_s, sum(interaction_s) as talk_s,
           sum(hold_s) as hold_s, sum(after_call_s) as after_call_s
    from calls where helped group by 1
),
planned as (
    select s.work_date as d, count(*) as people_scheduled, sum(s.paid_min) / 60.0 as paid_hours,
           sum(s.shift_end_min - s.shift_start_min - case when c.weekend then 15 else 80 end) / 60.0 as scheduled_phone_hours
    from schedule s join calendar c using (work_date) group by 1
),
absent as (
    select a.work_date as d,
           sum(a.minutes) filter (a.event_type in ('Sick', 'No show')) / 60.0      as unplanned_absent_hours,
           sum(a.minutes) filter (a.event_type in ('Vacation', 'Training')) / 60.0 as planned_absent_hours,
           -- paid time includes breaks and a meeting that were never phone time
           sum(a.minutes - case when c.weekend then 15 else 50 end) filter (a.event_type <> 'Late') / 60.0 as absent_phone_hours,
           count(*) filter (a.event_type = 'Late')                                 as late_arrivals
    from attendance a join calendar c using (work_date) group by 1
),
worked as (
    select work_date as d, count(*) as people_working, sum(on_phone_min) / 60.0 as phone_hours,
           sum(off_schedule_min) / 60.0 as off_schedule_hours, sum(overtime_min) / 60.0 as overtime_hours,
           sum(on_phone_min - overtime_min + off_schedule_min + planned_off_phone_min) / 60.0 as shift_hours
    from agent_activity group by 1
),
reviewed as (
    select k.work_date as d, count(*) as reviews,
           sum(greeting + privacy_check + accurate_answer + courtesy + next_steps) as quality_points,
           count(*) filter (critical_error) as critical_errors
    from quality_reviews q join (
        select contact_id, cast(answered_at as date) as work_date from contacts where answered_at is not null
    ) k using (contact_id) group by 1
),
rated as (
    select k.work_date as d, count(*) as ratings, sum(rating) as rating_points
    from surveys s join (
        select contact_id, cast(answered_at as date) as work_date from contacts where answered_at is not null
    ) k using (contact_id) group by 1
),
expected as (
    select work_date as d, sum(forecast_calls) as forecast_calls, sum(forecast_calls * forecast_handle_s) as forecast_work_s
    from forecast group by 1
)
select
    c.work_date, c.week_start, c.weekend, c.open_min, c.close_min,
    b.* exclude (d), w.* exclude (d), p.* exclude (d),
    coalesce(a.unplanned_absent_hours, 0) as unplanned_absent_hours, coalesce(a.planned_absent_hours, 0) as planned_absent_hours,
    coalesce(a.absent_phone_hours, 0) as absent_phone_hours, coalesce(a.late_arrivals, 0) as late_arrivals,
    k.* exclude (d),
    coalesce(q.reviews, 0) as reviews, coalesce(q.quality_points, 0) as quality_points, coalesce(q.critical_errors, 0) as critical_errors,
    coalesce(r.ratings, 0) as ratings, coalesce(r.rating_points, 0) as rating_points,
    e.* exclude (d),
    abs(b.calls - e.forecast_calls) as forecast_miss
from calendar c
join by_call_date b on b.d = c.work_date
join by_work_date w on w.d = c.work_date
join planned p      on p.d = c.work_date
join worked k       on k.d = c.work_date
join expected e     on e.d = c.work_date
left join absent a   on a.d = c.work_date
left join reviewed q on q.d = c.work_date
left join rated r    on r.d = c.work_date
where c.has_data;

create or replace table periods as
with grains as (select unnest(['Day', 'Week', 'Month']) as grain),
added as (
    select
        grain,
        case grain when 'Day' then work_date when 'Week' then week_start else date_trunc('month', work_date)::date end as period_start,
        count(*) as open_days,
        sum(columns(* exclude (grain, work_date, week_start, weekend, open_min, close_min)))
    from day_facts cross join grains
    group by grain, period_start
),
middles as (   -- medians can't be added up, so they are worked out for each period from the calls themselves
    select
        grain,
        case grain when 'Day' then c.call_date when 'Week' then k.week_start else date_trunc('month', c.call_date)::date end as period_start,
        median(line_wait_s) filter (outcome = 'Answered') / 60.0 as median_wait_min
    from calls c join calendar k on k.work_date = c.call_date cross join grains
    group by 1, 2
)
select
    a.grain,
    a.period_start,
    a.open_days,
    a.calls,
    a.forecast_calls,
    a.calls / a.forecast_calls - 1                              as over_forecast,
    a.forecast_miss / a.calls                                   as forecast_error,
    a.answered, a.called_back, a.callback_missed, a.callback_owed, a.hung_up, a.within_5_min,
    a.handled,
    a.within_5_min / a.answered                                 as service_level,
    a.line_wait_s / a.answered / 60.0                           as avg_wait_min,
    m.median_wait_min,
    a.callback_wait_s / nullif(a.called_back, 0) / 60.0         as avg_callback_wait_min,
    a.hung_up / a.calls                                         as abandon_rate,
    (a.called_back + a.callback_missed + a.callback_owed) / a.calls as callback_rate,
    a.repeat_calls / a.calls                                    as repeat_rate,
    a.handle_s / a.handled / 60.0                               as handle_min,
    a.talk_s / a.handled / 60.0                                 as talk_min,
    a.hold_s / a.handled / 60.0                                 as hold_min,
    a.after_call_s / a.handled / 60.0                           as after_call_min,
    a.handle_s / 3600.0                                         as handle_hours,
    a.phone_hours,
    a.handle_s / 3600.0 / a.phone_hours                         as occupancy,
    a.handled / a.phone_hours                                   as calls_per_phone_hour,
    a.people_scheduled / a.open_days                            as people_scheduled_avg,
    a.people_working / a.open_days                              as people_working_avg,
    a.paid_hours,
    a.scheduled_phone_hours,
    a.absent_phone_hours,
    a.off_schedule_hours,
    a.overtime_hours,
    1 - a.off_schedule_hours / a.shift_hours                    as adherence,
    a.unplanned_absent_hours / a.paid_hours                     as unplanned_absence,
    a.planned_absent_hours / a.paid_hours                       as planned_absence,
    a.late_arrivals,
    a.reviews,
    a.quality_points / nullif(a.reviews, 0)                     as quality,
    a.critical_errors,
    a.ratings,
    a.rating_points / nullif(a.ratings, 0)                      as satisfaction,
    a.forecast_work_s / 3600.0                                  as forecast_work_hours
from added a join middles m using (grain, period_start);
