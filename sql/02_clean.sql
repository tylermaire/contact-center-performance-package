-- 02 Clean
-- Every raw row ends up in exactly one place: contacts or rejected_contacts.
-- A report that quietly drops rows can't be trusted, so each rejection carries its reason.

create or replace table labeled as
select
    *,
    row_number() over (partition by contact_id order by initiation_ts) as copy_number,
    case
        when row_number() over (partition by contact_id order by initiation_ts) > 1 then 'Duplicate of another row'
        when queue_name = 'Test line'                                              then 'Test call'
        when contact_id is null or enqueue_ts is null                              then 'Missing key or time'
    end as reject_reason
from raw_contacts;

create or replace table rejected_contacts as
select * exclude (copy_number) from labeled where reject_reason is not null;

create or replace table contacts as
select
    contact_id,
    previous_contact_id,
    initiation_method,
    -- The phone system stores UTC. Reports need the local clock, including daylight saving time.
    timezone('America/Chicago', timezone('UTC', enqueue_ts))            as entered_line_at,
    timezone('America/Chicago', timezone('UTC', connected_to_agent_ts)) as answered_at,
    timezone('America/Chicago', timezone('UTC', disconnect_ts))         as ended_at,
    upper(trim(agent_username))                                         as agent_username,
    -- A few records leave the line before they enter it because two clocks disagreed. Their wait is zero.
    greatest(0, date_diff('second', enqueue_ts, coalesce(connected_to_agent_ts, dequeue_ts))) as wait_s,
    dequeue_ts < enqueue_ts                                             as clock_fixed,
    interaction_s,
    hold_s,
    after_call_s,
    coalesce(interaction_s, 0) + coalesce(hold_s, 0) + coalesce(after_call_s, 0) as handle_s,
    disconnect_reason,
    customer_key,
    coalesce(contact_reason, 'Not recorded')                            as contact_reason,
    language
from labeled
where reject_reason is null;

drop table labeled;
