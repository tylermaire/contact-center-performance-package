-- 10 Checks
-- The reports are only built if every line here passes.

create or replace table checks as
with month_sum as (select sum(calls) as n from periods where grain = 'Month'),
     week_sum  as (select sum(calls) as n from periods where grain = 'Week'),
     day_sum   as (select sum(calls) as n from periods where grain = 'Day')
select 1 as number, 'Every raw row is either used or rejected with a reason' as name,
       (select count(*) from raw_contacts) = (select count(*) from contacts) + (select count(*) from rejected_contacts) as passed
union all select 2, 'Each contact appears once', (select count(*) = count(distinct contact_id) from contacts)
union all select 3, 'Every caller has exactly one outcome',
       (select count(*) from calls) = (select count(*) from contacts where initiation_method = 'INBOUND') and (select count(*) = 0 from calls where outcome is null)
union all select 4, 'Every callback traces back to the call that asked for it',
       (select count(*) = 0 from contacts b anti join contacts i on b.previous_contact_id = i.contact_id where b.initiation_method = 'CALLBACK')
union all select 5, 'No wait or call time is negative', (select count(*) = 0 from calls where line_wait_s < 0 or handle_s < 0 or callback_wait_s < 0)
union all select 6, 'Every call arrived while the lines were open',
       (select count(*) = 0 from calls c left join calendar k on k.work_date = c.call_date
         where k.work_date is null or c.half_hour_min < k.open_min or c.half_hour_min >= k.close_min)
union all select 7, 'Nobody answered a call on a day they were out',
       (select count(*) = 0 from calls c join attendance a on a.username = c.agent_username and a.work_date = c.work_date and a.event_type <> 'Late')
union all select 8, 'Days, weeks and months add up to the same number of calls',
       (select n from day_sum) = (select n from week_sum) and (select n from week_sum) = (select n from month_sum) and (select n from day_sum) = (select count(*) from calls)
union all select 9, 'The causes of being short add up to the total, every week and month',
       (select max(abs(hours_short - (short_in_the_plan + more_calls + longer_calls + more_people_out + off_schedule + overtime_worked))) < 0.5 from drivers)
union all select 10, 'Half hour forecasts add up to the daily forecast',
       (select max(abs(h.f - d.forecast_calls)) < 0.01 from (select work_date, sum(forecast_calls) f from half_hours group by 1) h join day_facts d using (work_date))
union all select 11, 'Quality scores are between 0 and 100',
       (select min(greeting + privacy_check + accurate_answer + courtesy + next_steps) >= 0 and max(greeting + privacy_check + accurate_answer + courtesy + next_steps) <= 100 from quality_reviews)
union all select 12, 'Scorecards account for every call handled', (select sum(calls_handled) from people_months) = (select count(*) from calls where helped);
