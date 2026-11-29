<#
  ICAR scheduler script (Maaden) - runs the ICAR checks in the database; it sends NO e-mail itself (no SMTP, no password).
  Copy it to a folder on the scheduling-engine server; the two tasks in ICAR_Scheduled_Tasks_Maaden.json call it
  (set $ScriptFolder in each task's action):  -Mode DueToday (daily 07:00) and -Mode WeeklyDrafts (Monday 06:00).
  Manual run on the engine server:  .\Invoke-IcarScheduler.ps1 -Mode WeeklyDrafts

    Mode DueToday      daily check: queues the "Due TODAY" owner e-mail (N2) for every Open / In progress / Awaiting MOC ICAR
                       due today. The task "ICAR - E-mail owners (AI SMTP)" then sends it through Asset Intellect's SMTP.
                       It first refreshes the owner list from Active Directory (same as SyncUsers; a failure there is only logged).
    Mode WeeklyDrafts  weekly screening: the top-10 bad actors per site become Draft ICARs on the Drafts page.
    Mode SyncUsers     copies the domain users (LDAP filter in dbo.ICAR_Alarm_Config DirectoryFilter) into dbo.ICAR_Alarm_Directory,
                       so every domain user can be picked as an ICAR owner. Users that left AD are switched off, never deleted.

  The engine only records the exit code (and this log):
    0 ok | 2 SqlClient missing | 4 the run failed | 6 can't connect to SQL (other)
    <SQL error number> e.g. 18456 login failed, 4060 can't open database, 229 permission denied
  Log: $LogFolder\ICAR_<Mode>_<date>.log on the engine server.
#>
param(
    [string]$Mode       = 'DueToday',                 # DueToday | WeeklyDrafts | SyncUsers
    [string]$SqlServer  = 'DC3-DBAS-LOBA',
    [string]$Database   = 'AIPortal',
    [string]$PeriodEnd  = '',                         # WeeklyDrafts: '' = the 7 days to today (live), LatestData = last day in the alarm data, or yyyy-MM-dd
    [string]$LogFolder  = 'C:\ICAR\Logs'
)
$ErrorActionPreference = 'Stop'
try { if (-not (Test-Path $LogFolder)) { New-Item -ItemType Directory -Path $LogFolder -Force | Out-Null } } catch { }
$logFile = Join-Path $LogFolder ("ICAR_{0}_{1:yyyyMMdd}.log" -f $Mode, (Get-Date))
function Write-Log([string]$m) {
    $line = "{0:yyyy-MM-dd HH:mm:ss}  {1}" -f (Get-Date), $m
    Write-Output $line
    try { Add-Content -Path $logFile -Value $line -Encoding UTF8 } catch { }
}
switch ($Mode) {
    'DueToday'     { $runType = 'Daily' }
    'WeeklyDrafts' { $runType = 'Weekly' }
    'SyncUsers'    { $runType = 'SyncUsers' }
    default        { Write-Log "Unknown Mode '$Mode' (DueToday, WeeklyDrafts or SyncUsers)."; exit 1 }
}
Write-Log ("---- ICAR {0} on {1}/{2} as {3}\{4} ({5})" -f $Mode, $SqlServer, $Database, $env:USERDOMAIN, $env:USERNAME, $env:COMPUTERNAME)

try { $cn = New-Object System.Data.SqlClient.SqlConnection "Server=$SqlServer;Database=$Database;Integrated Security=SSPI;Connect Timeout=15;Application Name=ICAR scheduler ($Mode)" }
catch { Write-Log "System.Data.SqlClient not available: $($_.Exception.Message)"; exit 2 }
try { $cn.Open() }
catch {
    $e = $_.Exception; while ($e.InnerException -and -not ($e -is [System.Data.SqlClient.SqlException])) { $e = $e.InnerException }
    Write-Log "Can't connect to SQL: $($e.Message)"
    if ($e -is [System.Data.SqlClient.SqlException] -and $e.Number -gt 0) { exit $e.Number } else { exit 6 }
}
function Invoke-Scalar([string]$sql, [hashtable]$p = @{}, [int]$timeout = 60) {
    $c = $cn.CreateCommand(); $c.CommandText = $sql; $c.CommandTimeout = $timeout
    foreach ($k in $p.Keys) { [void]$c.Parameters.AddWithValue($k, $(if ($null -eq $p[$k]) { [DBNull]::Value } else { $p[$k] })) }
    return $c.ExecuteScalar()
}

# ---- owner directory: all (filtered) domain users -> dbo.ICAR_Alarm_Directory --------------------------------------
function Sync-IcarDirectory {
    if (-not (Invoke-Scalar "SELECT CASE WHEN OBJECT_ID('dbo.ICAR_Alarm_Directory','U') IS NULL THEN 0 ELSE 1 END")) { Write-Log 'Directory: table dbo.ICAR_Alarm_Directory not installed - skipped.'; return }
    $cfg = @{}
    $c = $cn.CreateCommand(); $c.CommandText = "SELECT Name, ISNULL(Value, N'') AS Value FROM dbo.ICAR_Alarm_Config WHERE Name LIKE N'Directory%'"
    $r = $c.ExecuteReader(); while ($r.Read()) { $cfg[[string]$r['Name']] = [string]$r['Value'] }; $r.Close()
    if ($cfg['DirectorySync'] -ne '1') { Write-Log 'Directory: DirectorySync is not 1 - skipped.'; return }
    $domain = if ($cfg['DirectoryDomain']) { $cfg['DirectoryDomain'] } else { $env:USERDOMAIN }
    $filter = if ($cfg['DirectoryFilter']) { $cfg['DirectoryFilter'] } else { '(&(objectCategory=person)(objectClass=user)(mail=*)(!(userAccountControl:1.2.840.113556.1.4.803:=2)))' }
    $root = if ($cfg['DirectorySearchRoot']) { New-Object System.DirectoryServices.DirectoryEntry ("LDAP://" + $cfg['DirectorySearchRoot']) } else { New-Object System.DirectoryServices.DirectoryEntry }
    $ds = New-Object System.DirectoryServices.DirectorySearcher($root, $filter)
    $ds.PageSize = 1000; $ds.SizeLimit = 0; $ds.ServerTimeLimit = [TimeSpan]::FromMinutes(5)
    foreach ($pn in 'samaccountname','displayname','mail','department') { [void]$ds.PropertiesToLoad.Add($pn) }
    $t = New-Object System.Data.DataTable
    foreach ($col in 'UserName','DisplayName','EmailAddress','Department') { [void]$t.Columns.Add($col, [string]) }
    $seen = @{}
    $res = $ds.FindAll()
    try {
        foreach ($u in $res) {
            $p = $u.Properties
            if (-not $p['samaccountname'] -or $p['samaccountname'].Count -eq 0) { continue }
            $login = [string]$p['samaccountname'][0]
            $key = $login.ToLowerInvariant(); if ($seen.ContainsKey($key)) { continue }; $seen[$key] = 1
            $cut = { param($v) if ($v -and $v.Count) { $x = [string]$v[0]; if ($x.Length -gt 256) { $x.Substring(0, 256) } else { $x } } else { $null } }
            $row = $t.NewRow(); $row.UserName = "$domain\$login"
            $dn = & $cut $p['displayname']; $ml = & $cut $p['mail']; $dp = & $cut $p['department']
            $row.DisplayName = if ($dn) { $dn } else { [DBNull]::Value }
            $row.EmailAddress = if ($ml) { $ml } else { [DBNull]::Value }
            $row.Department = if ($dp) { $dp } else { [DBNull]::Value }
            $t.Rows.Add($row)
        }
    } finally { $res.Dispose() }
    if ($t.Rows.Count -eq 0) { Write-Log "Directory: AD returned no users for filter $filter - nothing changed."; return }
    $c = $cn.CreateCommand(); $c.CommandText = 'CREATE TABLE #dir (UserName nvarchar(256) NOT NULL PRIMARY KEY, DisplayName nvarchar(256) NULL, EmailAddress nvarchar(256) NULL, Department nvarchar(256) NULL);'; [void]$c.ExecuteNonQuery()
    $bc = New-Object System.Data.SqlClient.SqlBulkCopy($cn); $bc.DestinationTableName = '#dir'; $bc.BulkCopyTimeout = 600
    foreach ($col in 'UserName','DisplayName','EmailAddress','Department') { [void]$bc.ColumnMappings.Add($col, $col) }
    $bc.WriteToServer($t); $bc.Close()
    $c = $cn.CreateCommand(); $c.CommandTimeout = 600; $c.CommandText = @"
SET NOCOUNT ON;
DECLARE @a TABLE (Act nvarchar(10));
MERGE dbo.ICAR_Alarm_Directory AS t
USING #dir AS s ON t.UserName = s.UserName
WHEN MATCHED AND (t.Enabled = 0 OR ISNULL(t.DisplayName, N'') <> ISNULL(s.DisplayName, N'') OR ISNULL(t.EmailAddress, N'') <> ISNULL(s.EmailAddress, N'') OR ISNULL(t.Department, N'') <> ISNULL(s.Department, N''))
    THEN UPDATE SET DisplayName = s.DisplayName, EmailAddress = s.EmailAddress, Department = s.Department, Enabled = 1, SyncedOn = GETDATE()
WHEN NOT MATCHED BY TARGET THEN INSERT (UserName, DisplayName, EmailAddress, Department) VALUES (s.UserName, s.DisplayName, s.EmailAddress, s.Department)
WHEN NOT MATCHED BY SOURCE AND t.Enabled = 1 THEN UPDATE SET Enabled = 0, SyncedOn = GETDATE()
OUTPUT `$action INTO @a;
DROP TABLE #dir;
SELECT CONCAT(N'added ', SUM(CASE WHEN Act = N'INSERT' THEN 1 ELSE 0 END), N', updated / switched off ', SUM(CASE WHEN Act = N'UPDATE' THEN 1 ELSE 0 END),
              N'; enabled now ', (SELECT COUNT(*) FROM dbo.ICAR_Alarm_Directory WHERE Enabled = 1)) FROM @a;
"@
    Write-Log ("Directory: {0} users read from AD ({1}); {2}" -f $t.Rows.Count, $domain, $c.ExecuteScalar())
}

$exit = 0
if ($Mode -eq 'SyncUsers') {
    try { Sync-IcarDirectory }
    catch { Write-Log "ERROR (directory): $($_.Exception.GetBaseException().Message)"; $exit = 4 }
    finally { $cn.Close() }
    Write-Log "exit $exit"
    exit $exit
}
if ($Mode -eq 'DueToday') {
    try { Sync-IcarDirectory } catch { Write-Log "WARNING (directory sync, the due-date check still runs): $($_.Exception.GetBaseException().Message)" }
}
try {
    $pe = $null
    if ($runType -eq 'Weekly' -and $PeriodEnd) {
        if ($PeriodEnd -eq 'LatestData') {
            $pe = Invoke-Scalar @"
DECLARE @sql nvarchar(max) = N'', @d date;
SELECT @sql = @sql + CASE WHEN @sql = N'' THEN N'' ELSE N' UNION ALL ' END + N'SELECT MAX([TimeStamp]) AS T FROM dbo.' + QUOTENAME(SourceSynonym)
FROM dbo.ICAR_Alarm_Site WHERE Enabled = 1 AND SourceSynonym IS NOT NULL;
IF @sql <> N'' BEGIN SET @sql = N'SELECT @d = CAST(MAX(T) AS date) FROM (' + @sql + N') x'; EXEC sp_executesql @sql, N'@d date OUTPUT', @d = @d OUTPUT; END;
SELECT @d;
"@ -timeout 300
            if ($pe -is [DBNull]) { $pe = $null }
        } else { $pe = [datetime]::ParseExact($PeriodEnd, 'yyyy-MM-dd', $null) }
    }
    # adding a row to dbo.ICAR_Alarm_Run runs the check in the database (OUTPUT INTO: the table has a trigger)
    $id = Invoke-Scalar "DECLARE @o TABLE (ID int); INSERT dbo.ICAR_Alarm_Run (RunType, PeriodEnd, CreatedBy) OUTPUT inserted.ID INTO @o VALUES (@t, @pe, N'Scheduling engine'); SELECT TOP 1 ID FROM @o;" -p @{ '@t' = $runType; '@pe' = $pe } -timeout 1800
    $c = $cn.CreateCommand(); $c.CommandText = 'SELECT Status, Message FROM dbo.ICAR_Alarm_Run WHERE ID = @id'; [void]$c.Parameters.AddWithValue('@id', $id)
    $r = $c.ExecuteReader(); [void]$r.Read(); $st = [string]$r['Status']; $msg = [string]$r['Message']; $r.Close()
    Write-Log ("{0} run #{1} ({2}): {3}" -f $runType, $id, $st, $msg)
    if ($st -ne 'Done') { $exit = 4 }
}
catch {
    $e = $_.Exception; while ($e.InnerException -and -not ($e -is [System.Data.SqlClient.SqlException])) { $e = $e.InnerException }
    Write-Log "ERROR: $($e.Message)"
    if ($e -is [System.Data.SqlClient.SqlException] -and $e.Number -gt 0) { $exit = $e.Number } else { $exit = 4 }
}
finally { $cn.Close() }
Write-Log "exit $exit"
exit $exit
