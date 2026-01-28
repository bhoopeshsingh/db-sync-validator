-- Check for locks on NETGEN.ONLINE_MARKETING_DETAILS table

-- 1. Check for any locks on the table
SELECT 
    s.sid,
    s.serial#,
    s.username,
    s.osuser,
    s.machine,
    s.program,
    s.status,
    s.last_call_et AS seconds_in_wait,
    l.type AS lock_type,
    DECODE(l.lmode, 
        0, 'None',
        1, 'Null',
        2, 'Row Share (SS)',
        3, 'Row Exclusive (SX)',
        4, 'Share (S)',
        5, 'Share Row Exclusive (SSX)',
        6, 'Exclusive (X)',
        l.lmode) AS lock_mode,
    o.object_name,
    o.owner
FROM 
    v$locked_object lo
    JOIN v$session s ON lo.session_id = s.sid
    JOIN dba_objects o ON lo.object_id = o.object_id
    JOIN v$lock l ON s.sid = l.sid
WHERE 
    o.owner = 'NETGEN'
    AND o.object_name = 'ONLINE_MARKETING_DETAILS';

-- 2. Check for blocking sessions
SELECT 
    blocking.sid AS blocking_sid,
    blocking.serial# AS blocking_serial,
    blocking.username AS blocking_user,
    blocked.sid AS blocked_sid,
    blocked.serial# AS blocked_serial,
    blocked.username AS blocked_user,
    blocked.sql_id,
    blocked.event,
    blocked.wait_time,
    blocked.seconds_in_wait
FROM 
    v$session blocking
    JOIN v$session blocked ON blocking.sid = blocked.blocking_session
WHERE 
    blocked.blocking_session IS NOT NULL;

-- 3. Check current SQL being executed on the table
SELECT 
    s.sid,
    s.serial#,
    s.username,
    s.status,
    s.sql_id,
    sq.sql_text,
    s.last_call_et AS seconds_running
FROM 
    v$session s
    LEFT JOIN v$sql sq ON s.sql_id = sq.sql_id
WHERE 
    s.username = 'NETGEN'
    AND UPPER(sq.sql_text) LIKE '%ONLINE_MARKETING_DETAILS%'
    AND s.status = 'ACTIVE';

-- 4. Check table statistics (to see if COUNT might be slow)
SELECT 
    table_name,
    num_rows,
    blocks,
    avg_row_len,
    ROUND(num_rows * avg_row_len / 1024 / 1024, 2) AS estimated_size_mb,
    last_analyzed
FROM 
    dba_tables
WHERE 
    owner = 'NETGEN'
    AND table_name = 'ONLINE_MARKETING_DETAILS';

-- 5. Check for long-running queries
SELECT 
    s.sid,
    s.serial#,
    s.username,
    s.status,
    s.sql_id,
    ROUND(s.last_call_et/60, 2) AS minutes_running,
    sq.sql_text
FROM 
    v$session s
    LEFT JOIN v$sql sq ON s.sql_id = sq.sql_id
WHERE 
    s.last_call_et > 300  -- Running for more than 5 minutes
    AND s.username IS NOT NULL
ORDER BY 
    s.last_call_et DESC;
