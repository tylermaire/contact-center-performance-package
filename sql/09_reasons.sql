-- 09 What people call about
-- Hours matter more than counts: a short question asked often can still use a lot of the day.

create or replace table reasons_months as
select
    date_trunc('month', call_date)::date                        as month,
    contact_reason,
    count(*)                                                    as calls,
    count(*) / sum(count(*)) over (partition by date_trunc('month', call_date)::date) as share_of_calls,
    count(*) filter (helped)                                    as handled,
    sum(handle_s) filter (helped) / 3600.0                      as handle_hours,
    avg(handle_s) filter (helped) / 60.0                        as handle_min,
    count(*) filter (called_again) / count(*)                   as called_again_rate,
    count(*) filter (outcome = 'Hung up') / count(*)            as abandon_rate
from calls
group by 1, 2;

-- Source for the pivot table: small enough for Excel, detailed enough to slice.
create or replace table pivot_source as
select
    strftime(call_date, '%Y-%m')                                as month,
    strftime(call_date, '%A')                                   as weekday,
    call_date,
    contact_reason                                              as reason,
    outcome,
    count(*)                                                    as calls,
    round(coalesce(sum(handle_s), 0) / 3600.0, 3)               as handle_hours,
    count(*) filter (is_repeat)                                 as repeat_calls
from calls
group by all;
