-- 07 Why were we short of people?
-- Compares the hours callers needed with the hours people were on the phones, then splits the gap into causes.
-- The parts always add up to the total. Check 9 in 10_checks.sql proves it for every week and month.

create or replace table drivers as
with base as (
    select
        grain, period_start, calls, forecast_calls,
        forecast_work_hours,
        calls * handle_min / 60.0                               as needed_hours,
        forecast_work_hours / forecast_calls                    as forecast_hours_per_call,
        handle_min / 60.0                                       as hours_per_call,
        scheduled_phone_hours, absent_phone_hours, off_schedule_hours, overtime_hours, phone_hours,
        scheduled_phone_hours * 0.90                            as planned_phone_hours     -- plans allow for 10% of people out
    from periods where grain in ('Week', 'Month')
)
select
    grain, period_start,
    needed_hours,
    phone_hours,
    needed_hours - phone_hours                                  as hours_short,
    forecast_work_hours - planned_phone_hours                   as short_in_the_plan,
    (calls - forecast_calls) * forecast_hours_per_call          as more_calls,
    calls * (hours_per_call - forecast_hours_per_call)          as longer_calls,
    absent_phone_hours - scheduled_phone_hours * 0.10           as more_people_out,
    off_schedule_hours                                          as off_schedule,
    -overtime_hours                                             as overtime_worked
from base;
