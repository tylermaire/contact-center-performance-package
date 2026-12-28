-- 05 Half hours
-- What supervisors look at during the day: calls against forecast, waits and people, by half hour.

create or replace table half_hours as
with arrived as (
    select
        call_date, half_hour_min,
        count(*)                                              as calls,
        count(*) filter (outcome = 'Answered')                as answered,
        count(*) filter (within_5_min)                        as within_5_min,
        count(*) filter (outcome = 'Hung up')                 as hung_up,
        count(*) filter (outcome in ('Called back', 'Callback missed', 'Callback still owed')) as asked_callback,
        sum(line_wait_s) filter (outcome = 'Answered')        as line_wait_s
    from calls group by all
),
on_calls as (
    select
        cast(answered_at as date)                             as work_date,
        date_part('hour', answered_at) * 60 + floor(date_part('minute', answered_at) / 30) * 30 as half_hour_min,
        count(distinct agent_username)                        as people_answering
    from contacts where answered_at is not null group by all
)
select
    f.work_date,
    f.half_hour_min,
    f.forecast_calls,
    coalesce(a.calls, 0)           as calls,
    coalesce(a.answered, 0)        as answered,
    coalesce(a.within_5_min, 0)    as within_5_min,
    coalesce(a.hung_up, 0)         as hung_up,
    coalesce(a.asked_callback, 0)  as asked_callback,
    coalesce(a.line_wait_s, 0)     as line_wait_s,
    coalesce(o.people_answering, 0) as people_answering
from forecast f
join calendar c on c.work_date = f.work_date and c.has_data
left join arrived  a on a.call_date = f.work_date and a.half_hour_min = f.half_hour_min
left join on_calls o on o.work_date = f.work_date and o.half_hour_min = f.half_hour_min;
