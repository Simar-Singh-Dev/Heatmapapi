<#
  PAP alarm KPI cache - inline script for an Asset Intellect Scheduling Engine PowerShell action.
  Task 'Alarm KPI - PAP cache', every 10 minutes, runs as the engine account (MAADEN\svc_DSApps).

  Keeps small tables in ASPortal (schema kpi) up to date for the PAP KPI pages (v20):
    kpi.PAP_Alarms    rolling copy of dbo._Maaden_DCS_ProcessAlarms_1 (last 70 days), indexed on TimeStamp
    kpi.PAP_Msgs      operator state messages only (CAL / bypass / AUT-MAN / alarm OFF-shelve), last 400 days
    kpi.PAP_Tags      every tag with the first and last time it was seen
    kpi.PAP_Episodes  alarms still active, and past activations that lasted more than 24 h (for stale alarms)
    kpi.PAP_Ops       every operator / system message with its change type worked out once (last 70 days)
    kpi.PAP_Agg10     alarm counts per 10 minutes, tag prefix and alarm state           <- KPI-01..05, 10, trends, records
    kpi.PAP_AggTag    annunciated counts per 10 minutes and alarm, with chatter / fleeting counts <- KPI-06, 07, top 10
  The KPI pages read only these pre-counted tables, so a page costs the server almost nothing.
  The last 10-minute slots are counted again every run, so late rows and chatter that spans a run are included.

  The Alarm Sentinel table is ONLY READ: new rows by its ID key (primary key), in batches, READ COMMITTED,
  a short lock timeout and low deadlock priority so the ingest always wins. No triggers, no indexes, no changes on it.
  Each run stops after $BudgetS seconds and the next run carries on, so a run never piles up behind another.
  First run: creates the kpi tables (needs CREATE TABLE in ASPortal) and copies the history (may take several runs).
  Windows authentication, no passwords.
#>
$SqlServer = 'DC3-DBAS-LOBA'
$Database  = 'ASPortal'
$BudgetS   = 240           # work per run, seconds (the task runs every 10 minutes)
$BatchRows = 50000         # rows read from the Alarm Sentinel table per step
$KeepDays  = 70            # days kept in kpi.PAP_Alarms (reports need 31 + 30 for the stale detail)

$ErrorActionPreference = 'Stop'
$sql = @"
SET NOCOUNT ON; SET XACT_ABORT ON; SET LOCK_TIMEOUT 15000; SET DEADLOCK_PRIORITY LOW;
DECLARE @Budget int = $BudgetS, @Batch int = $BatchRows, @Keep int = $KeepDays;
DECLARE @ops int = 0, @aggs int = 0, @late datetime2, @a datetime2, @b datetime2, @pend bigint, @aggId bigint, @dto bigint, @mx datetime2, @cand datetime2;
DECLARE @t0 datetime2 = SYSDATETIME(), @last bigint, @n int, @copied bigint = 0, @wm bigint, @hi bigint, @maxid bigint, @msgs int = 0, @eps int = 0, @lk int;
-- never two runs at the same time
EXEC @lk = sys.sp_getapplock @Resource = N'kpi.PAP_cache', @LockMode = N'Exclusive', @LockOwner = N'Session', @LockTimeout = 0;
IF @lk < 0 BEGIN SELECT 0 AS RowsCopied, 0 AS MsgsAdded, 0 AS EpisodesAdded, 0 AS OpsAdded, 0 AS SlotsCounted, CAST(NULL AS bigint) AS CopiedToId, CAST(NULL AS bigint) AS DerivedToId, CAST(NULL AS datetime2) AS LatestAlarm, CAST(NULL AS datetime2) AS CountedTo, -1 AS Seconds; RETURN; END

-- 1. objects (created once)
IF SCHEMA_ID('kpi') IS NULL EXEC (N'CREATE SCHEMA kpi AUTHORIZATION dbo');
IF OBJECT_ID('kpi.PAP_SyncState') IS NULL
    CREATE TABLE kpi.PAP_SyncState (Name varchar(20) NOT NULL PRIMARY KEY, LastId bigint NOT NULL, UpdatedOn datetime2 NOT NULL);
IF OBJECT_ID('kpi.PAP_Alarms') IS NULL
BEGIN
    SELECT TOP (0) [ID] + 0 AS [ID], [TimeStamp], [Source], ISNULL([Condition], N'') AS [Condition], [ActiveState], [AckRequired], [AckState],
           [Priority], [Data], [Description], [Operator]
    INTO kpi.PAP_Alarms FROM dbo.[_Maaden_DCS_ProcessAlarms_1];
    CREATE CLUSTERED INDEX CIX_kpi_PAP_Alarms ON kpi.PAP_Alarms ([TimeStamp], [ID]);
    CREATE UNIQUE NONCLUSTERED INDEX UX_kpi_PAP_Alarms_ID ON kpi.PAP_Alarms ([ID]);
END
IF OBJECT_ID('kpi.PAP_Msgs') IS NULL
BEGIN
    SELECT TOP (0) * INTO kpi.PAP_Msgs FROM kpi.PAP_Alarms;
    CREATE CLUSTERED INDEX CIX_kpi_PAP_Msgs ON kpi.PAP_Msgs ([TimeStamp], [ID]);
    CREATE UNIQUE NONCLUSTERED INDEX UX_kpi_PAP_Msgs_ID ON kpi.PAP_Msgs ([ID]);
END
IF OBJECT_ID('kpi.PAP_Tags') IS NULL
BEGIN
    SELECT TOP (0) [Source], [TimeStamp] AS FirstSeen, [TimeStamp] AS LastSeen INTO kpi.PAP_Tags FROM kpi.PAP_Alarms;
    CREATE UNIQUE NONCLUSTERED INDEX UX_kpi_PAP_Tags ON kpi.PAP_Tags ([Source]);
END
IF OBJECT_ID('kpi.PAP_Episodes') IS NULL
BEGIN
    SELECT TOP (0) [Source], [Condition], [Description] AS Descr, [TimeStamp] AS StartTs, [TimeStamp] AS EndTs INTO kpi.PAP_Episodes FROM kpi.PAP_Alarms;
    ALTER TABLE kpi.PAP_Episodes ALTER COLUMN EndTs datetime2 NULL;
    CREATE CLUSTERED INDEX CIX_kpi_PAP_Episodes ON kpi.PAP_Episodes (StartTs);
    CREATE NONCLUSTERED INDEX IX_kpi_PAP_Episodes_Open ON kpi.PAP_Episodes ([Source], [Condition]) WHERE EndTs IS NULL;
END
IF OBJECT_ID('kpi.PAP_Ops') IS NULL
BEGIN
    SELECT TOP (0) *, CAST(NULL AS varchar(30)) AS Cat INTO kpi.PAP_Ops FROM kpi.PAP_Alarms;
    CREATE CLUSTERED INDEX CIX_kpi_PAP_Ops ON kpi.PAP_Ops ([TimeStamp], [ID]);
    CREATE UNIQUE NONCLUSTERED INDEX UX_kpi_PAP_Ops_ID ON kpi.PAP_Ops ([ID]);
    CREATE NONCLUSTERED INDEX IX_kpi_PAP_Ops_Cat ON kpi.PAP_Ops (Cat, [TimeStamp]) INCLUDE ([Source]);
END
IF OBJECT_ID('kpi.PAP_Agg10') IS NULL
BEGIN
    SELECT TOP (0) [TimeStamp], LEFT([Source], 5) AS [Source], [Condition], [ActiveState], [AckState], [AckRequired], [Priority], CAST(0 AS int) AS N
    INTO kpi.PAP_Agg10 FROM kpi.PAP_Alarms;
    CREATE CLUSTERED INDEX CIX_kpi_PAP_Agg10 ON kpi.PAP_Agg10 ([TimeStamp]);
END
IF OBJECT_ID('kpi.PAP_AggTag') IS NULL
BEGIN
    SELECT TOP (0) [TimeStamp], [Source], [Condition], [Priority], [ActiveState], [AckRequired], CAST(0 AS int) AS N, CAST(0 AS int) AS NChat, CAST(0 AS int) AS NFleet
    INTO kpi.PAP_AggTag FROM kpi.PAP_Alarms;
    CREATE CLUSTERED INDEX CIX_kpi_PAP_AggTag ON kpi.PAP_AggTag ([TimeStamp], [Source]);
END
IF NOT EXISTS (SELECT 1 FROM kpi.PAP_SyncState WHERE Name = 'ops')     INSERT kpi.PAP_SyncState VALUES ('ops', 0, SYSDATETIME());
IF NOT EXISTS (SELECT 1 FROM kpi.PAP_SyncState WHERE Name = 'agg')     INSERT kpi.PAP_SyncState VALUES ('agg', 0, SYSDATETIME());
IF NOT EXISTS (SELECT 1 FROM kpi.PAP_SyncState WHERE Name = 'aggfrom') INSERT kpi.PAP_SyncState VALUES ('aggfrom', -1, SYSDATETIME());   -- minutes after 2000-01-01 still to count again, -1 = none
IF NOT EXISTS (SELECT 1 FROM kpi.PAP_SyncState WHERE Name = 'copy')    INSERT kpi.PAP_SyncState VALUES ('copy', ISNULL((SELECT MAX([ID]) FROM kpi.PAP_Alarms), 0), SYSDATETIME());
IF NOT EXISTS (SELECT 1 FROM kpi.PAP_SyncState WHERE Name = 'derived') INSERT kpi.PAP_SyncState VALUES ('derived', 0, SYSDATETIME());

-- 2. copy the new Alarm Sentinel rows (read only, by ID)
WHILE DATEDIFF(second, @t0, SYSDATETIME()) < @Budget
BEGIN
    SELECT @last = LastId FROM kpi.PAP_SyncState WHERE Name = 'copy';
    BEGIN TRAN;
    INSERT INTO kpi.PAP_Alarms ([ID], [TimeStamp], [Source], [Condition], [ActiveState], [AckRequired], [AckState], [Priority], [Data], [Description], [Operator])
    SELECT TOP (@Batch) s.[ID], s.[TimeStamp], s.[Source], ISNULL(s.[Condition], N''), s.[ActiveState], s.[AckRequired], s.[AckState], s.[Priority], s.[Data], s.[Description], s.[Operator]
    FROM dbo.[_Maaden_DCS_ProcessAlarms_1] s WHERE s.[ID] > @last ORDER BY s.[ID];
    SET @n = @@ROWCOUNT;
    UPDATE kpi.PAP_SyncState SET LastId = ISNULL((SELECT MAX([ID]) FROM kpi.PAP_Alarms WHERE [ID] > @last), @last), UpdatedOn = SYSDATETIME() WHERE Name = 'copy';
    COMMIT;
    SET @copied += @n;
    IF @n < @Batch BREAK;
END
-- rows that got a lower ID but were committed after the last run (re-check the last 20,000 IDs)
SELECT @last = LastId FROM kpi.PAP_SyncState WHERE Name = 'copy';
IF OBJECT_ID('tempdb..#late') IS NOT NULL DROP TABLE #late;
SELECT s.[ID], s.[TimeStamp] INTO #late FROM dbo.[_Maaden_DCS_ProcessAlarms_1] s
WHERE s.[ID] > @last - 20000 AND s.[ID] <= @last AND NOT EXISTS (SELECT 1 FROM kpi.PAP_Alarms c WHERE c.[ID] = s.[ID])
  AND s.[TimeStamp] >= DATEADD(day, -@Keep, SYSDATETIME());
SELECT @late = MIN([TimeStamp]) FROM #late;
INSERT INTO kpi.PAP_Alarms ([ID], [TimeStamp], [Source], [Condition], [ActiveState], [AckRequired], [AckState], [Priority], [Data], [Description], [Operator])
SELECT s.[ID], s.[TimeStamp], s.[Source], ISNULL(s.[Condition], N''), s.[ActiveState], s.[AckRequired], s.[AckState], s.[Priority], s.[Data], s.[Description], s.[Operator]
FROM dbo.[_Maaden_DCS_ProcessAlarms_1] s
WHERE s.[ID] > @last - 20000 AND s.[ID] <= @last AND NOT EXISTS (SELECT 1 FROM kpi.PAP_Alarms c WHERE c.[ID] = s.[ID])
  AND s.[TimeStamp] >= DATEADD(day, -@Keep, SYSDATETIME());
SET @copied += @@ROWCOUNT;
BEGIN   -- late rows: their operator messages too
    INSERT INTO kpi.PAP_Msgs SELECT a.* FROM kpi.PAP_Alarms a
    WHERE a.[ID] > @last - 20000 AND a.[ID] <= (SELECT LastId FROM kpi.PAP_SyncState WHERE Name = 'derived') AND a.[Condition] = N''
      AND (a.[Data] LIKE '% CAL %[[] %@%]%' OR a.[Data] LIKE '% NCL %[[] %@%]%' OR a.[Data] LIKE '%=BYPASS%old=%' OR a.[Data] LIKE '%old=BYPASS%'
        OR a.[Data] LIKE '% MAN  old=%' OR a.[Data] LIKE '% AUT  old=%' OR a.[Data] LIKE '% CAS  old=%' OR a.[Data] LIKE '% RCAS  old=%'
        OR a.[Data] LIKE '%Alarm OFF%' OR a.[Data] LIKE '%SHELV%' OR a.[Data] LIKE '%Alarm ON%')
      AND NOT EXISTS (SELECT 1 FROM kpi.PAP_Msgs m WHERE m.[ID] = a.[ID]);
    SET @msgs += @@ROWCOUNT;
END

-- 3. derived tables from the newly copied rows (messages, tags, alarm episodes), 200,000 IDs per step
SELECT @maxid = LastId FROM kpi.PAP_SyncState WHERE Name = 'copy';
WHILE DATEDIFF(second, @t0, SYSDATETIME()) < @Budget
BEGIN
    SELECT @wm = LastId FROM kpi.PAP_SyncState WHERE Name = 'derived';
    IF @wm >= @maxid BREAK;
    SET @hi = CASE WHEN @maxid - @wm > 200000 THEN @wm + 200000 ELSE @maxid END;
    BEGIN TRAN;
    INSERT INTO kpi.PAP_Msgs SELECT a.* FROM kpi.PAP_Alarms a
    WHERE a.[ID] > @wm AND a.[ID] <= @hi AND a.[Condition] = N''
      AND (a.[Data] LIKE '% CAL %[[] %@%]%' OR a.[Data] LIKE '% NCL %[[] %@%]%' OR a.[Data] LIKE '%=BYPASS%old=%' OR a.[Data] LIKE '%old=BYPASS%'
        OR a.[Data] LIKE '% MAN  old=%' OR a.[Data] LIKE '% AUT  old=%' OR a.[Data] LIKE '% CAS  old=%' OR a.[Data] LIKE '% RCAS  old=%'
        OR a.[Data] LIKE '%Alarm OFF%' OR a.[Data] LIKE '%SHELV%' OR a.[Data] LIKE '%Alarm ON%')
      AND NOT EXISTS (SELECT 1 FROM kpi.PAP_Msgs m WHERE m.[ID] = a.[ID]);
    SET @msgs += @@ROWCOUNT;

    MERGE kpi.PAP_Tags AS g
    USING (SELECT a.[Source], MIN(a.[TimeStamp]) AS f, MAX(a.[TimeStamp]) AS l FROM kpi.PAP_Alarms a
           WHERE a.[ID] > @wm AND a.[ID] <= @hi AND a.[Source] IS NOT NULL GROUP BY a.[Source]) AS x
    ON g.[Source] = x.[Source]
    WHEN MATCHED THEN UPDATE SET FirstSeen = CASE WHEN x.f < g.FirstSeen THEN x.f ELSE g.FirstSeen END, LastSeen = CASE WHEN x.l > g.LastSeen THEN x.l ELSE g.LastSeen END
    WHEN NOT MATCHED THEN INSERT ([Source], FirstSeen, LastSeen) VALUES (x.[Source], x.f, x.l);

    -- alarm episodes: an episode starts at the first activation after a return and ends at the next return
    IF OBJECT_ID('tempdb..#ev') IS NOT NULL DROP TABLE #ev;
    SELECT a.[Source] AS Src, a.[Condition] AS Cond, a.[TimeStamp] AS Ts, a.[ID] AS Rid, a.[Description] AS Descr,
           CASE WHEN a.[ActiveState] = 'NOT ACTIVE' THEN 1 ELSE 0 END AS IsRet, 0 AS Ex
    INTO #ev FROM kpi.PAP_Alarms a
    WHERE a.[ID] > @wm AND a.[ID] <= @hi AND a.[Condition] <> N'' AND a.[Source] IS NOT NULL
      AND (a.[ActiveState] = 'NOT ACTIVE' OR (a.[ActiveState] = 'ACTIVE' AND a.[AckRequired] = 'ACKREQD' AND ISNULL(a.[Priority], '') <> 'Logging'));
    INSERT INTO #ev (Src, Cond, Ts, Rid, Descr, IsRet, Ex)
    SELECT e.[Source], e.[Condition], e.StartTs, -1, e.Descr, 0, 1 FROM kpi.PAP_Episodes e
    WHERE e.EndTs IS NULL AND EXISTS (SELECT 1 FROM #ev v WHERE v.Src = e.[Source] AND v.Cond = e.[Condition]);
    IF OBJECT_ID('tempdb..#op') IS NOT NULL DROP TABLE #op;
    SELECT grp.Src, grp.Cond, grp.Descr, grp.StartTs, grp.Ex, LEAD(grp.RetTs) OVER (PARTITION BY grp.Src, grp.Cond ORDER BY grp.g) AS EndTs
    INTO #op
    FROM (SELECT r.Src, r.Cond, r.g, MAX(r.Ex) AS Ex, MAX(CASE WHEN r.IsRet = 0 THEN r.Descr END) AS Descr,
                 MIN(CASE WHEN r.IsRet = 0 THEN r.Ts END) AS StartTs, MIN(CASE WHEN r.IsRet = 1 THEN r.Ts END) AS RetTs
          FROM (SELECT v.*, SUM(v.IsRet) OVER (PARTITION BY v.Src, v.Cond ORDER BY v.Ts, v.Rid ROWS UNBOUNDED PRECEDING) AS g FROM #ev v) r
          GROUP BY r.Src, r.Cond, r.g) grp;
    UPDATE e SET EndTs = o.EndTs
    FROM kpi.PAP_Episodes e JOIN #op o ON o.Ex = 1 AND o.EndTs IS NOT NULL AND e.[Source] = o.Src AND e.[Condition] = o.Cond
    WHERE e.EndTs IS NULL;
    INSERT INTO kpi.PAP_Episodes ([Source], [Condition], Descr, StartTs, EndTs)
    SELECT o.Src, o.Cond, o.Descr, o.StartTs, o.EndTs FROM #op o WHERE o.Ex = 0 AND o.StartTs IS NOT NULL;
    SET @eps += @@ROWCOUNT;
    -- an episode that ended within 24 h of its start can never be a stale alarm: drop it
    DELETE FROM kpi.PAP_Episodes WHERE EndTs IS NOT NULL AND EndTs <= DATEADD(hour, 24, StartTs);

    UPDATE kpi.PAP_SyncState SET LastId = @hi, UpdatedOn = SYSDATETIME() WHERE Name = 'derived';
    COMMIT;
END

-- 3b. operator / system messages with their change type (same CASE as the pages used to work out on every view)
SELECT @dto = LastId FROM kpi.PAP_SyncState WHERE Name = 'derived';
SELECT @wm = LastId FROM kpi.PAP_SyncState WHERE Name = 'ops';
INSERT INTO kpi.PAP_Ops SELECT t.*, CASE WHEN ISNULL(t.[Condition], '') <> '' THEN NULL
 WHEN t.[Data] LIKE '%Alarm OFF%' THEN 'Alarm OFF' WHEN t.[Data] LIKE '%Alarm ON%' THEN 'Alarm ON'
 WHEN (t.[Data] LIKE '% CAL %[[] %@%]%' AND t.[Data] NOT LIKE '%old=%') THEN 'CAL mode' WHEN (t.[Data] LIKE '% NCL %[[] %@%]%' AND t.[Data] NOT LIKE '%old=%') THEN 'CAL removed'
 WHEN (t.[Data] LIKE '%=BYPASS%old=%') OR (t.[Data] LIKE '%old=BYPASS%') THEN 'Bypass / override'
 WHEN t.[Data] LIKE '%old=%' AND (t.[Data] LIKE '% PH  =%' OR t.[Data] LIKE '% PL  =%' OR t.[Data] LIKE '% HH  =%' OR t.[Data] LIKE '% LL  =%' OR t.[Data] LIKE '% SH  =%'
  OR t.[Data] LIKE '% SL  =%' OR t.[Data] LIKE '% VL  =%' OR t.[Data] LIKE '% DL  =%' OR t.[Data] LIKE '% MH  =%' OR t.[Data] LIKE '% ML  =%') THEN 'Alarm setting change'
 WHEN t.[Data] LIKE '% SV  =%old=%' THEN 'SV change' WHEN t.[Data] LIKE '% MV  =%old=%' THEN 'MV change'
 WHEN t.[Data] LIKE '% MAN  old=%' OR t.[Data] LIKE '% AUT  old=%' OR t.[Data] LIKE '% CAS  old=%' OR t.[Data] LIKE '% RCAS  old=%' OR t.[Data] LIKE '% PRD  old=%' OR t.[Data] LIKE '% IMAN  old=%' THEN 'Mode change'
 WHEN t.[Data] LIKE '%old=%' THEN 'Other operator change' ELSE 'Other message' END AS Cat FROM kpi.PAP_Alarms t     -- late rows
WHERE t.[ID] > @last - 20000 AND t.[ID] <= @wm AND t.[Condition] = N'' AND NOT EXISTS (SELECT 1 FROM kpi.PAP_Ops o WHERE o.[ID] = t.[ID]);
SET @ops += @@ROWCOUNT;
WHILE DATEDIFF(second, @t0, SYSDATETIME()) < @Budget
BEGIN
    SELECT @wm = LastId FROM kpi.PAP_SyncState WHERE Name = 'ops';
    IF @wm >= @dto BREAK;
    SET @hi = CASE WHEN @dto - @wm > 200000 THEN @wm + 200000 ELSE @dto END;
    BEGIN TRAN;
    INSERT INTO kpi.PAP_Ops SELECT t.*, CASE WHEN ISNULL(t.[Condition], '') <> '' THEN NULL
 WHEN t.[Data] LIKE '%Alarm OFF%' THEN 'Alarm OFF' WHEN t.[Data] LIKE '%Alarm ON%' THEN 'Alarm ON'
 WHEN (t.[Data] LIKE '% CAL %[[] %@%]%' AND t.[Data] NOT LIKE '%old=%') THEN 'CAL mode' WHEN (t.[Data] LIKE '% NCL %[[] %@%]%' AND t.[Data] NOT LIKE '%old=%') THEN 'CAL removed'
 WHEN (t.[Data] LIKE '%=BYPASS%old=%') OR (t.[Data] LIKE '%old=BYPASS%') THEN 'Bypass / override'
 WHEN t.[Data] LIKE '%old=%' AND (t.[Data] LIKE '% PH  =%' OR t.[Data] LIKE '% PL  =%' OR t.[Data] LIKE '% HH  =%' OR t.[Data] LIKE '% LL  =%' OR t.[Data] LIKE '% SH  =%'
  OR t.[Data] LIKE '% SL  =%' OR t.[Data] LIKE '% VL  =%' OR t.[Data] LIKE '% DL  =%' OR t.[Data] LIKE '% MH  =%' OR t.[Data] LIKE '% ML  =%') THEN 'Alarm setting change'
 WHEN t.[Data] LIKE '% SV  =%old=%' THEN 'SV change' WHEN t.[Data] LIKE '% MV  =%old=%' THEN 'MV change'
 WHEN t.[Data] LIKE '% MAN  old=%' OR t.[Data] LIKE '% AUT  old=%' OR t.[Data] LIKE '% CAS  old=%' OR t.[Data] LIKE '% RCAS  old=%' OR t.[Data] LIKE '% PRD  old=%' OR t.[Data] LIKE '% IMAN  old=%' THEN 'Mode change'
 WHEN t.[Data] LIKE '%old=%' THEN 'Other operator change' ELSE 'Other message' END AS Cat FROM kpi.PAP_Alarms t
    WHERE t.[ID] > @wm AND t.[ID] <= @hi AND t.[Condition] = N'' AND NOT EXISTS (SELECT 1 FROM kpi.PAP_Ops o WHERE o.[ID] = t.[ID]);
    SET @ops += @@ROWCOUNT;
    UPDATE kpi.PAP_SyncState SET LastId = @hi, UpdatedOn = SYSDATETIME() WHERE Name = 'ops';
    COMMIT;
END

-- 3c. pre-counted tables: count again every 10-minute slot from the earliest new (or late) row onwards, one day per step
SELECT @aggId = LastId FROM kpi.PAP_SyncState WHERE Name = 'agg';
IF @dto > @aggId OR @late IS NOT NULL
BEGIN
    SELECT @cand = MIN(x.ts) FROM (SELECT MIN([TimeStamp]) AS ts FROM kpi.PAP_Alarms WHERE [ID] > @aggId AND [ID] <= @dto UNION ALL SELECT @late) x;
    IF @cand IS NOT NULL
    BEGIN
        SET @cand = DATEADD(minute, DATEDIFF(minute, '2000-01-01', @cand) / 10 * 10 - 10, '2000-01-01');      -- one slot earlier: chatter / fleeting look 60 s ahead
        IF @cand < DATEADD(day, -@Keep, SYSDATETIME()) SET @cand = DATEADD(day, -@Keep, SYSDATETIME());
        SELECT @pend = LastId FROM kpi.PAP_SyncState WHERE Name = 'aggfrom';
        IF @pend < 0 OR DATEDIFF(minute, '2000-01-01', @cand) < @pend SET @pend = DATEDIFF(minute, '2000-01-01', @cand);
        UPDATE kpi.PAP_SyncState SET LastId = @pend, UpdatedOn = SYSDATETIME() WHERE Name = 'aggfrom';
    END
    UPDATE kpi.PAP_SyncState SET LastId = CASE WHEN @dto > @aggId THEN @dto ELSE @aggId END, UpdatedOn = SYSDATETIME() WHERE Name = 'agg';
END
SELECT @mx = MAX([TimeStamp]) FROM kpi.PAP_Alarms WHERE [ID] <= @dto;
WHILE DATEDIFF(second, @t0, SYSDATETIME()) < @Budget
BEGIN
    SELECT @pend = LastId FROM kpi.PAP_SyncState WHERE Name = 'aggfrom';
    IF @pend < 0 BREAK;
    SET @a = DATEADD(minute, CAST(@pend AS int), '2000-01-01'); SET @b = DATEADD(day, 1, @a);
    IF OBJECT_ID('tempdb..#ev2') IS NOT NULL DROP TABLE #ev2;
    -- alarm rows of the slot range (+2 minutes to see what follows), with the next state of the same alarm
    SELECT t.[ID], t.[TimeStamp] AS Ts, t.[Source], t.[Condition], t.[Priority], t.[ActiveState], t.[AckRequired],
           LEAD(t.[ActiveState]) OVER (PARTITION BY t.[Source], t.[Condition] ORDER BY t.[TimeStamp], t.[ID]) AS NextState,
           LEAD(t.[TimeStamp])   OVER (PARTITION BY t.[Source], t.[Condition] ORDER BY t.[TimeStamp], t.[ID]) AS NextTs
    INTO #ev2 FROM kpi.PAP_Alarms t
    WHERE t.[TimeStamp] >= @a AND t.[TimeStamp] < DATEADD(minute, 2, @b) AND t.[ID] <= @dto AND t.[Condition] <> N'' AND ISNULL(t.[Priority], '') <> 'Logging';
    BEGIN TRAN;
    DELETE FROM kpi.PAP_Agg10  WHERE [TimeStamp] >= @a AND [TimeStamp] < @b;
    DELETE FROM kpi.PAP_AggTag WHERE [TimeStamp] >= @a AND [TimeStamp] < @b;
    INSERT INTO kpi.PAP_Agg10 ([TimeStamp], [Source], [Condition], [ActiveState], [AckState], [AckRequired], [Priority], N)
    SELECT DATEADD(minute, DATEDIFF(minute, '2000-01-01', t.[TimeStamp]) / 10 * 10, '2000-01-01'), LEFT(t.[Source], 5), CASE WHEN t.[Condition] = N'' THEN N'' ELSE N'*' END,
           t.[ActiveState], t.[AckState], t.[AckRequired], t.[Priority], COUNT(*)
    FROM kpi.PAP_Alarms t WHERE t.[TimeStamp] >= @a AND t.[TimeStamp] < @b AND t.[ID] <= @dto
    GROUP BY DATEADD(minute, DATEDIFF(minute, '2000-01-01', t.[TimeStamp]) / 10 * 10, '2000-01-01'), LEFT(t.[Source], 5), CASE WHEN t.[Condition] = N'' THEN N'' ELSE N'*' END,
           t.[ActiveState], t.[AckState], t.[AckRequired], t.[Priority];
    SET @aggs += @@ROWCOUNT;
    -- annunciated activations: chatter = the 2nd next activation of the same alarm within 60 s; fleeting = returns within 10 s
    INSERT INTO kpi.PAP_AggTag ([TimeStamp], [Source], [Condition], [Priority], [ActiveState], [AckRequired], N, NChat, NFleet)
    SELECT DATEADD(minute, DATEDIFF(minute, '2000-01-01', x.Ts) / 10 * 10, '2000-01-01'), x.[Source], x.[Condition], x.[Priority], 'ACTIVE', 'ACKREQD', COUNT(*), SUM(x.Chat), SUM(x.Fleet)
    FROM (SELECT v.*, CASE WHEN v.NextState = 'NOT ACTIVE' AND DATEDIFF(millisecond, v.Ts, v.NextTs) < 10000 THEN 1 ELSE 0 END AS Fleet,
                 CASE WHEN DATEDIFF(second, v.Ts, LEAD(v.Ts, 2) OVER (PARTITION BY v.[Source], v.[Condition] ORDER BY v.Ts, v.[ID])) <= 60 THEN 1 ELSE 0 END AS Chat
          FROM #ev2 v WHERE v.[ActiveState] = 'ACTIVE' AND v.[AckRequired] = 'ACKREQD') x
    WHERE x.Ts < @b
    GROUP BY DATEADD(minute, DATEDIFF(minute, '2000-01-01', x.Ts) / 10 * 10, '2000-01-01'), x.[Source], x.[Condition], x.[Priority];
    UPDATE kpi.PAP_SyncState SET LastId = CASE WHEN @mx IS NULL OR @b > @mx THEN -1 ELSE DATEDIFF(minute, '2000-01-01', @b) END, UpdatedOn = SYSDATETIME() WHERE Name = 'aggfrom';
    COMMIT;
END

-- 4. housekeeping (small steps)
DECLARE @k int = 0;
WHILE @k < 20 AND DATEDIFF(second, @t0, SYSDATETIME()) < @Budget + 60
BEGIN
    DELETE TOP (20000) FROM kpi.PAP_Alarms WHERE [TimeStamp] < DATEADD(day, -@Keep, SYSDATETIME())
      AND [ID] <= (SELECT LastId FROM kpi.PAP_SyncState WHERE Name = 'derived');
    IF @@ROWCOUNT < 20000 BREAK;
    SET @k += 1;
END
DELETE TOP (20000) FROM kpi.PAP_Msgs WHERE [TimeStamp] < DATEADD(day, -400, SYSDATETIME());
DELETE TOP (20000) FROM kpi.PAP_Episodes WHERE EndTs < DATEADD(day, -@Keep, SYSDATETIME());
DELETE TOP (20000) FROM kpi.PAP_Ops    WHERE [TimeStamp] < DATEADD(day, -@Keep, SYSDATETIME());
DELETE TOP (50000) FROM kpi.PAP_Agg10  WHERE [TimeStamp] < DATEADD(day, -@Keep, SYSDATETIME());
DELETE TOP (50000) FROM kpi.PAP_AggTag WHERE [TimeStamp] < DATEADD(day, -@Keep, SYSDATETIME());

EXEC sys.sp_releaseapplock @Resource = N'kpi.PAP_cache', @LockOwner = N'Session';
SELECT @copied AS RowsCopied, @msgs AS MsgsAdded, @eps AS EpisodesAdded, @ops AS OpsAdded, @aggs AS SlotsCounted,
       (SELECT MAX([TimeStamp]) FROM kpi.PAP_Agg10) AS CountedTo,
       (SELECT LastId FROM kpi.PAP_SyncState WHERE Name = 'copy') AS CopiedToId,
       (SELECT LastId FROM kpi.PAP_SyncState WHERE Name = 'derived') AS DerivedToId,
       (SELECT MAX([TimeStamp]) FROM kpi.PAP_Alarms) AS LatestAlarm,
       DATEDIFF(second, @t0, SYSDATETIME()) AS Seconds;
"@

$cn = New-Object Data.SqlClient.SqlConnection "Server=$SqlServer;Database=$Database;Integrated Security=True;TrustServerCertificate=True;Application Name=AS_PAP_KPI_Cache"
try {
  $cn.Open()
  $cmd = $cn.CreateCommand(); $cmd.CommandText = $sql; $cmd.CommandTimeout = $BudgetS + 300
  $rd = $cmd.ExecuteReader()
  if (-not $rd.Read()) { throw 'no result row returned' }
  if ([int]$rd['Seconds'] -lt 0) { Write-Output 'Previous run still busy - skipped.' }
  else {
    Write-Output ('{0} PAP cache: {1:N0} rows copied, {2:N0} state messages, {3:N0} episodes, {4:N0} operator messages, {5:N0} count rows; copied to ID {6}, derived to ID {7}; latest alarm {8}, counted to {9}; {10} s' -f
      (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $rd['RowsCopied'], $rd['MsgsAdded'], $rd['EpisodesAdded'], $rd['OpsAdded'], $rd['SlotsCounted'], $rd['CopiedToId'], $rd['DerivedToId'], $rd['LatestAlarm'], $rd['CountedTo'], $rd['Seconds'])
    if ([long]$rd['DerivedToId'] -lt [long]$rd['CopiedToId']) { Write-Output 'Still catching up - the next run continues.' }
  }
  $rd.Close()
} catch {
  throw "PAP KPI cache FAILED: $($_.Exception.Message)"
} finally { $cn.Close() }
