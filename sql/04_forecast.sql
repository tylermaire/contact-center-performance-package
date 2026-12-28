-- 04 Forecast
-- The forecast a planner could really have made at the time.
-- Each week's calls = the same week last year x recent growth, locked three weeks ahead.
-- The first weeks of the season had no recent growth to learn from, so they use a 10% planning assumption.

create or replace table forecast_weeks as
with actual as (
    select date_trunc('week', call_date + 1)::date - 1 as week_start, count(*) as calls, avg(handle_s) filter (helped) as handle_s
    from calls group by 1
),
paired as (
    select
        l.week_start + 364                as week_start,      -- 52 weeks later lands on the same weekday
        l.calls                           as last_year_calls,
        a.calls                           as calls,
        a.handle_s                        as handle_s
    from last_year_weeks l
    left join actual a on a.week_start = l.week_start + 364
)
select
    week_start,
    last_year_calls,
    calls,
    coalesce(sum(calls)           over known
           / sum(case when calls is not null then last_year_calls end) over known, 1.10) as growth,
    last_year_calls * coalesce(sum(calls) over known
           / sum(case when calls is not null then last_year_calls end) over known, 1.10) as forecast_calls,
    coalesce(avg(handle_s) over known, 16.5 * 60)                                        as forecast_handle_s
from paired
window known as (order by week_start rows between 6 preceding and 4 preceding);

-- Spread each week over its open days, then over the half hours of each day.
create or replace table forecast as
with day_weight as (
    select
        c.work_date, c.week_start, c.weekend, c.open_min, c.close_min,
        p.weight
          * case when c.weekend then 1
                 else (select sum(weight) from interval_pattern i where i.day_type = 'weekday' and i.half_hour_min < c.close_min)
                    / (select sum(weight) from interval_pattern i where i.day_type = 'weekday' and i.half_hour_min < 960) end
          -- planners knew the two deadline days would run heavy
          * case when c.work_date in (date '2025-12-15', date '2026-01-15') then 1.3 else 1 end as w
    from calendar c join day_pattern p on p.iso_weekday = isodow(c.work_date)
),
days as (
    select d.*, f.forecast_handle_s,
           f.forecast_calls * d.w / sum(d.w) over (partition by d.week_start) as day_calls
    from day_weight d join forecast_weeks f on f.week_start = d.week_start
)
select
    d.work_date,
    i.half_hour_min,
    d.day_calls * i.weight / sum(i.weight) over (partition by d.work_date) as forecast_calls,
    d.forecast_handle_s
from days d
join interval_pattern i
  on i.day_type = case when d.weekend then 'weekend' else 'weekday' end
 and i.half_hour_min >= d.open_min and i.half_hour_min < d.close_min;
