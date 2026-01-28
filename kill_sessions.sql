-- Kill Oracle Sessions
-- Sessions to kill:
-- SID: 1329, SERIAL#: (need to get from v$session)
-- SID: 1909, SERIAL#: (need to get from v$session)

-- Step 1: Get the SERIAL# for each session
SELECT sid, serial#, username, status, 
       ROUND(last_call_et/60, 2) AS minutes_running,
       sql_id
FROM v$session
WHERE sid IN (1329, 1909);

-- Step 2: Kill the sessions (replace SERIAL# with actual values from above)
-- For SID 1329:
ALTER SYSTEM KILL SESSION '1329,<SERIAL#>' IMMEDIATE;

-- For SID 1909:
ALTER SYSTEM KILL SESSION '1909,<SERIAL#>' IMMEDIATE;

-- Example (if SERIAL# for 1329 is 12345 and for 1909 is 67890):
-- ALTER SYSTEM KILL SESSION '1329,12345' IMMEDIATE;
-- ALTER SYSTEM KILL SESSION '1909,67890' IMMEDIATE;

-- Step 3: Verify sessions are killed
SELECT sid, serial#, username, status
FROM v$session
WHERE sid IN (1329, 1909);
