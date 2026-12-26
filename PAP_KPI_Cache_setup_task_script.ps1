<#
  PAP alarm KPI cache - ONE-TIME SETUP, inline script for an Asset Intellect Scheduling Engine PowerShell action.
  Run it once (Manual Trigger) as the engine account MAADEN\svc_DSApps, BEFORE the task 'Alarm KPI - PAP cache'.

  It does what PAP_KPI_Cache_setup_DBA.sql does, as far as the engine account is allowed to:
    1. checks the account: who it is, its roles, and its rights (create tables, read the Alarm Sentinel PAP table)
    2. creates schema [kpi] and the eight kpi.PAP_* tables (empty) - nothing outside schema kpi
    3. gives SELECT on schema kpi to the logins that already read the Alarm Sentinel PAP table (data source 6)
  Each step reports OK / SKIPPED / NEEDS DBA with the exact line to send to the DBA if the account lacks a right.
  The Alarm Sentinel table dbo._Maaden_DCS_ProcessAlarms_1 is only read (column types copied). Safe to run again.
#>
$SqlServer = 'DC3-DBAS-LOBA'
$Database  = 'ASPortal'

$ErrorActionPreference = 'Stop'
$sql = @"
SET NOCOUNT ON;
DECLARE @r TABLE (Step int IDENTITY, Item nvarchar(100), Result nvarchar(20), Detail nvarchar(1000));
DECLARE @me sysname = SUSER_SNAME(), @u sysname = USER_NAME(), @src nvarchar(200) = N'dbo._Maaden_DCS_ProcessAlarms_1';

-- 1. the account
INSERT @r VALUES (N'Account', N'INFO', @me + N' (database user ' + @u + N')'
    + CASE WHEN IS_MEMBER('db_owner') = 1 THEN N', db_owner' ELSE N'' END
    + CASE WHEN IS_MEMBER('db_ddladmin') = 1 THEN N', db_ddladmin' ELSE N'' END
    + CASE WHEN IS_MEMBER('db_datareader') = 1 THEN N', db_datareader' ELSE N'' END
    + CASE WHEN IS_MEMBER('db_datawriter') = 1 THEN N', db_datawriter' ELSE N'' END);
IF OBJECT_ID(@src) IS NULL
    INSERT @r VALUES (N'Alarm Sentinel PAP table', N'FAILED', @src + N' not found (or not visible to this account)');
ELSE IF HAS_PERMS_BY_NAME(@src, 'OBJECT', 'SELECT') = 1
    INSERT @r VALUES (N'Alarm Sentinel PAP table', N'OK', N'can read ' + @src);
ELSE
    INSERT @r VALUES (N'Alarm Sentinel PAP table', N'NEEDS DBA', N'GRANT SELECT ON ' + @src + N' TO ' + QUOTENAME(@u) + N';');
IF NOT EXISTS (SELECT 1 FROM sys.indexes i JOIN sys.index_columns ic ON ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.key_ordinal = 1
               JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id WHERE i.object_id = OBJECT_ID(@src) AND c.name = 'ID')
    INSERT @r VALUES (N'ID key on the PAP table', N'WARNING', N'no index on [ID]: the cache would read the table slowly - tell Dimension');
ELSE
    INSERT @r VALUES (N'ID key on the PAP table', N'OK', N'new rows are read through the [ID] key (no table scans)');

-- 2. schema kpi
IF SCHEMA_ID('kpi') IS NOT NULL
    INSERT @r VALUES (N'Schema kpi', N'OK', N'already there');
ELSE
BEGIN
    BEGIN TRY
        EXEC (N'CREATE SCHEMA kpi AUTHORIZATION dbo');
        INSERT @r VALUES (N'Schema kpi', N'OK', N'created');
    END TRY
    BEGIN CATCH
        INSERT @r VALUES (N'Schema kpi', N'NEEDS DBA', N'CREATE SCHEMA kpi AUTHORIZATION dbo;  (' + ERROR_MESSAGE() + N')');
    END CATCH
END

-- 3. the eight tables (empty; the cache task fills them)
IF SCHEMA_ID('kpi') IS NOT NULL
BEGIN
BEGIN TRY
    IF OBJECT_ID('kpi.PAP_SyncState') IS NULL
        EXEC (N'CREATE TABLE kpi.PAP_SyncState (Name varchar(20) NOT NULL PRIMARY KEY, LastId bigint NOT NULL, UpdatedOn datetime2 NOT NULL);');
    IF OBJECT_ID('kpi.PAP_Alarms') IS NULL
        EXEC (N'SELECT TOP (0) [ID] + 0 AS [ID], [TimeStamp], [Source], ISNULL([Condition], N'''') AS [Condition], [ActiveState], [AckRequired], [AckState],
                     [Priority], [Data], [Description], [Operator] INTO kpi.PAP_Alarms FROM dbo.[_Maaden_DCS_ProcessAlarms_1];
              CREATE CLUSTERED INDEX CIX_kpi_PAP_Alarms ON kpi.PAP_Alarms ([TimeStamp], [ID]);
              CREATE UNIQUE NONCLUSTERED INDEX UX_kpi_PAP_Alarms_ID ON kpi.PAP_Alarms ([ID]);');
    IF OBJECT_ID('kpi.PAP_Msgs') IS NULL
        EXEC (N'SELECT TOP (0) * INTO kpi.PAP_Msgs FROM kpi.PAP_Alarms;
              CREATE CLUSTERED INDEX CIX_kpi_PAP_Msgs ON kpi.PAP_Msgs ([TimeStamp], [ID]);
              CREATE UNIQUE NONCLUSTERED INDEX UX_kpi_PAP_Msgs_ID ON kpi.PAP_Msgs ([ID]);');
    IF OBJECT_ID('kpi.PAP_Tags') IS NULL
        EXEC (N'SELECT TOP (0) [Source], [TimeStamp] AS FirstSeen, [TimeStamp] AS LastSeen INTO kpi.PAP_Tags FROM kpi.PAP_Alarms;
              CREATE UNIQUE NONCLUSTERED INDEX UX_kpi_PAP_Tags ON kpi.PAP_Tags ([Source]);');
    IF OBJECT_ID('kpi.PAP_Episodes') IS NULL
        EXEC (N'SELECT TOP (0) [Source], [Condition], [Description] AS Descr, [TimeStamp] AS StartTs, [TimeStamp] AS EndTs INTO kpi.PAP_Episodes FROM kpi.PAP_Alarms;
              ALTER TABLE kpi.PAP_Episodes ALTER COLUMN EndTs datetime2 NULL;
              CREATE CLUSTERED INDEX CIX_kpi_PAP_Episodes ON kpi.PAP_Episodes (StartTs);
              CREATE NONCLUSTERED INDEX IX_kpi_PAP_Episodes_Open ON kpi.PAP_Episodes ([Source], [Condition]) WHERE EndTs IS NULL;');
    IF OBJECT_ID('kpi.PAP_Ops') IS NULL
        EXEC (N'SELECT TOP (0) *, CAST(NULL AS varchar(30)) AS Cat INTO kpi.PAP_Ops FROM kpi.PAP_Alarms;
              CREATE CLUSTERED INDEX CIX_kpi_PAP_Ops ON kpi.PAP_Ops ([TimeStamp], [ID]);
              CREATE UNIQUE NONCLUSTERED INDEX UX_kpi_PAP_Ops_ID ON kpi.PAP_Ops ([ID]);
              CREATE NONCLUSTERED INDEX IX_kpi_PAP_Ops_Cat ON kpi.PAP_Ops (Cat, [TimeStamp]) INCLUDE ([Source]);');
    IF OBJECT_ID('kpi.PAP_Agg10') IS NULL
        EXEC (N'SELECT TOP (0) [TimeStamp], LEFT([Source], 5) AS [Source], [Condition], [ActiveState], [AckState], [AckRequired], [Priority], CAST(0 AS int) AS N
                INTO kpi.PAP_Agg10 FROM kpi.PAP_Alarms;
              CREATE CLUSTERED INDEX CIX_kpi_PAP_Agg10 ON kpi.PAP_Agg10 ([TimeStamp]);');
    IF OBJECT_ID('kpi.PAP_AggTag') IS NULL
        EXEC (N'SELECT TOP (0) [TimeStamp], [Source], [Condition], [Priority], [ActiveState], [AckRequired], CAST(0 AS int) AS N, CAST(0 AS int) AS NChat, CAST(0 AS int) AS NFleet
                INTO kpi.PAP_AggTag FROM kpi.PAP_Alarms;
              CREATE CLUSTERED INDEX CIX_kpi_PAP_AggTag ON kpi.PAP_AggTag ([TimeStamp], [Source]);');
    INSERT @r VALUES (N'Tables kpi.PAP_*', N'OK', N'PAP_Alarms, PAP_Msgs, PAP_Tags, PAP_Episodes, PAP_Ops, PAP_Agg10, PAP_AggTag, PAP_SyncState present');
END TRY
BEGIN CATCH
    INSERT @r VALUES (N'Tables kpi.PAP_*', N'NEEDS DBA', N'GRANT CREATE TABLE TO ' + QUOTENAME(@u) + N'; GRANT ALTER, SELECT, INSERT, UPDATE, DELETE ON SCHEMA::kpi TO ' + QUOTENAME(@u)
        + N';  (' + ERROR_MESSAGE() + N')');
END CATCH
END

-- 4. the cache task needs to fill the tables
IF SCHEMA_ID('kpi') IS NOT NULL
    INSERT @r VALUES (N'Rights to fill kpi tables',
        CASE WHEN HAS_PERMS_BY_NAME('kpi', 'SCHEMA', 'INSERT') = 1 AND HAS_PERMS_BY_NAME('kpi', 'SCHEMA', 'DELETE') = 1 AND HAS_PERMS_BY_NAME('kpi', 'SCHEMA', 'UPDATE') = 1 THEN N'OK' ELSE N'NEEDS DBA' END,
        CASE WHEN HAS_PERMS_BY_NAME('kpi', 'SCHEMA', 'INSERT') = 1 AND HAS_PERMS_BY_NAME('kpi', 'SCHEMA', 'DELETE') = 1 AND HAS_PERMS_BY_NAME('kpi', 'SCHEMA', 'UPDATE') = 1
             THEN N'insert / update / delete in schema kpi'
             ELSE N'GRANT ALTER, SELECT, INSERT, UPDATE, DELETE ON SCHEMA::kpi TO ' + QUOTENAME(@u) + N';' END);

-- 5. read access for the dashboards (whoever already reads the Alarm Sentinel PAP table or schema dbo)
IF SCHEMA_ID('kpi') IS NOT NULL
BEGIN
    DECLARE @name sysname, @g nvarchar(400);
    DECLARE rd CURSOR LOCAL FAST_FORWARD FOR
        SELECT DISTINCT pr.name FROM sys.database_permissions p JOIN sys.database_principals pr ON pr.principal_id = p.grantee_principal_id
        WHERE p.permission_name = 'SELECT' AND p.state IN ('G', 'W')
          AND ((p.class = 1 AND p.major_id = OBJECT_ID(@src)) OR (p.class = 3 AND p.major_id = SCHEMA_ID('dbo')));
    OPEN rd; FETCH NEXT FROM rd INTO @name;
    IF @@FETCH_STATUS <> 0
        INSERT @r VALUES (N'Dashboard read access', N'OK', N'no explicit grants on the PAP table: its readers are db_datareader / db_owner and can read kpi already');
    WHILE @@FETCH_STATUS = 0
    BEGIN
        SET @g = N'GRANT SELECT ON SCHEMA::kpi TO ' + QUOTENAME(@name) + N';';
        BEGIN TRY
            EXEC (@g);
            INSERT @r VALUES (N'Dashboard read access', N'OK', @g);
        END TRY
        BEGIN CATCH
            INSERT @r VALUES (N'Dashboard read access', N'NEEDS DBA', @g);
        END CATCH
        FETCH NEXT FROM rd INTO @name;
    END
    CLOSE rd; DEALLOCATE rd;
END
SELECT Step, Item, Result, Detail FROM @r ORDER BY Step;
"@

$cn = New-Object Data.SqlClient.SqlConnection "Server=$SqlServer;Database=$Database;Integrated Security=True;TrustServerCertificate=True;Application Name=AS_PAP_KPI_Cache_Setup"
$needsDba = @(); $failed = $false
try {
  $cn.Open()
  $cmd = $cn.CreateCommand(); $cmd.CommandText = $sql; $cmd.CommandTimeout = 300
  $rd = $cmd.ExecuteReader()
  while ($rd.Read()) {
    $line = '{0,-28} {1,-10} {2}' -f $rd['Item'], $rd['Result'], $rd['Detail']
    Write-Output $line
    if ($rd['Result'] -eq 'NEEDS DBA') { $needsDba += [string]$rd['Detail'] }
    if ($rd['Result'] -eq 'FAILED') { $failed = $true }
  }
  $rd.Close()
} catch {
  throw "PAP KPI cache setup FAILED: $($_.Exception.Message)"
} finally { $cn.Close() }

if ($needsDba.Count) {
  Write-Output ''
  Write-Output 'Send these lines to the DBA (database ASPortal), then run this setup again:'
  $needsDba | ForEach-Object { Write-Output ('  ' + ($_ -replace '\s+\(.*\)$', '')) }
  throw "PAP KPI cache setup: $($needsDba.Count) item(s) need the DBA - see the lines above."
}
if ($failed) { throw 'PAP KPI cache setup: a check FAILED - see above.' }
Write-Output ''
Write-Output 'Setup complete. Next: create the task ''Alarm KPI - PAP cache'' (PAP_KPI_Cache_task_script.ps1, every 10 minutes) and run it once.'
