-- 01 Load
-- Bring the raw exports in exactly as they arrived. Nothing is fixed here.
-- contact_records follows the layout of Amazon Connect contact records:
-- a callback is its own contact, and previous_contact_id points to the call that asked for it.

create or replace table raw_contacts    as select * from read_parquet('data/raw/contact_records.parquet');
create or replace table agents          as select * from read_parquet('data/raw/agents.parquet');
create or replace table schedule        as select * from read_parquet('data/raw/schedule.parquet');
create or replace table attendance      as select * from read_parquet('data/raw/attendance.parquet');
create or replace table agent_activity  as select * from read_parquet('data/raw/agent_activity.parquet');
create or replace table quality_reviews as select * from read_parquet('data/raw/quality_reviews.parquet');
create or replace table surveys         as select * from read_parquet('data/raw/surveys.parquet');
create or replace table calendar        as select * from read_parquet('data/raw/calendar.parquet');

-- Published history from the year before, used by the forecast
create or replace table last_year_weeks  as select * from read_csv('data/published/last_year_weeks.csv');
create or replace table day_pattern      as select * from read_csv('data/published/day_pattern.csv');
create or replace table interval_pattern as select * from read_csv('data/published/interval_pattern.csv');

-- Targets are examples. Change them here and every report follows.
create or replace table targets (measure varchar primary key, target double, warn double, better varchar, label varchar);
insert into targets values
    ('service_level',       0.80, 0.70, 'higher', 'Answered within 5 minutes'),
    ('abandon_rate',        0.05, 0.08, 'lower',  'Callers who hung up'),
    ('handle_min',          16.0, 17.0, 'lower',  'Handle time, minutes'),
    ('occupancy',           0.85, 0.92, 'lower',  'Occupancy'),
    ('adherence',           0.93, 0.90, 'higher', 'Schedule adherence'),
    ('unplanned_absence',   0.05, 0.07, 'lower',  'Unplanned absence'),
    ('quality',             88.0, 85.0, 'higher', 'Quality score'),
    ('satisfaction',        4.30, 4.10, 'higher', 'Caller rating, out of 5'),
    ('forecast_error',      0.10, 0.20, 'lower',  'Forecast error, daily'),
    ('repeat_rate',         0.18, 0.22, 'lower',  'Repeat calls within 7 days');
