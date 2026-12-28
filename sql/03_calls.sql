-- 03 Calls
-- One row per caller. A caller who asked for a callback is joined to the callback they got,
-- so "what happened to this person?" has a single answer.

create or replace table calls as
with joined as (
    select
        i.contact_id,
        i.customer_key,
        i.contact_reason,
        i.language,
        i.entered_line_at,
        cast(i.entered_line_at as date)                             as call_date,
        date_part('hour', i.entered_line_at) * 60
            + floor(date_part('minute', i.entered_line_at) / 30) * 30 as half_hour_min,
        case
            when i.agent_username is not null                       then 'Answered'
            when i.disconnect_reason <> 'CALLBACK_REQUESTED'        then 'Hung up'
            when b.contact_id is null                               then 'Callback still owed'
            when b.disconnect_reason = 'CUSTOMER_NEVER_ANSWERED'    then 'Callback missed'
            else                                                         'Called back'
        end                                                         as outcome,
        i.wait_s                                                    as line_wait_s,
        case when b.contact_id is not null
             then date_diff('second', i.entered_line_at, b.answered_at) end as callback_wait_s,
        coalesce(i.agent_username, b.agent_username)                as agent_username,
        case when i.agent_username is not null then i.handle_s else b.handle_s end         as handle_s,
        case when i.agent_username is not null then i.interaction_s else b.interaction_s end as interaction_s,
        case when i.agent_username is not null then i.hold_s else b.hold_s end             as hold_s,
        case when i.agent_username is not null then i.after_call_s else b.after_call_s end as after_call_s,
        cast(coalesce(i.answered_at, b.answered_at) as date)        as work_date
    from contacts i
    left join contacts b
           on b.previous_contact_id = i.contact_id
          and b.initiation_method = 'CALLBACK'
    where i.initiation_method = 'INBOUND'
)
select
    *,
    outcome in ('Answered', 'Called back')                          as helped,
    outcome = 'Answered' and line_wait_s <= 300                     as within_5_min,
    -- A repeat call is the same person calling again within 7 days, for any reason.
    coalesce(entered_line_at - lag(entered_line_at)  over person <= interval 7 day, false) as is_repeat,
    -- Looking the other way: did this call lead to another one? That points to calls that were not settled.
    coalesce(lead(entered_line_at) over person - entered_line_at <= interval 7 day, false) as called_again
from joined
window person as (partition by customer_key order by entered_line_at);
