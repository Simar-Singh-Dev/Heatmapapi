<#
  ICAR for Maaden (AMP-III + PAP) - database setup and maintenance, run as the SQL service account.

  Runs on any Maaden Windows PC that can reach DC3-DBAS-LOBA. Your own Windows login is NOT used for SQL:
  you are asked for the svc_DSApps password (Windows prompt, never stored), it is checked against AD first,
  and only the SQL connection runs as svc_DSApps (same as runas /netonly).

    .\ICAR-Maaden.ps1 -Action Check     # read-only pre-flight, changes nothing (alarm database: ASPortal)
    .\ICAR-Maaden.ps1 -Action Install   # creates / updates everything, ONE transaction
    .\ICAR-Maaden.ps1 -Action Links   -DraftsUrl .. -MyTasksUrl .. -OpenIcarsUrl ..   # e-mail links (after the page import)
    .\ICAR-Maaden.ps1 -Action WeeklyDrafts                         # top-10 bad actors per site -> Drafts, right now
    .\ICAR-Maaden.ps1 -Action SyncUsers                            # all domain users -> owner drop-downs, right now
    .\ICAR-Maaden.ps1 -Action Status                               # objects, row counts, last runs, e-mail queue

  If scripts are blocked:  Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
#>
[CmdletBinding()]
param(
    [ValidateSet('Check','Install','Links','WeeklyDrafts','SyncUsers','Status')][string]$Action = 'Check',
    [string]$Server         = 'DC3-DBAS-LOBA',
    [string]$Database       = 'AIPortal',
    [string]$AlarmDatabase  = 'ASPortal',  # the database holding _MaadenAMP3_DCS_ProcessAlarmsAMP3_2 and _Maaden_DCS_ProcessAlarms_1
    [string]$ServiceAccount = 'MAADEN\svc_DSApps',
    [string]$DraftsUrl, [string]$MyTasksUrl, [string]$OpenIcarsUrl,
    [string]$PeriodEnd      = ''           # WeeklyDrafts: '' = the 7 days to today, or yyyy-MM-dd
)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path

# ---------------------------------------------------------------- argument checks (before any password prompt)
if ($Action -in 'Check','Install') {
    if ($AlarmDatabase -notmatch '^[A-Za-z0-9_\- ]{1,128}$') { Write-Host 'Give -AlarmDatabase <name of the alarm database on the same SQL Server>. Nothing changed.' -ForegroundColor Yellow; return }
}
if ($Action -eq 'Install' -and -not (Test-Path (Join-Path $here 'ICAR_Maaden_Install.sql'))) { Write-Host 'ICAR_Maaden_Install.sql must be in the same folder as this script.' -ForegroundColor Red; return }
if ($Action -eq 'Links') {
    foreach ($u in @($DraftsUrl, $MyTasksUrl, $OpenIcarsUrl)) {
        $uri = $null
        if (-not [Uri]::TryCreate($u, 'Absolute', [ref]$uri) -or $uri.Scheme -notin 'https','http' -or $uri.Query -notmatch 'tabId=\d+') {
            Write-Host "Give the three page links copied from the browser, each with its tabId=...  ('$u' is not one). Nothing changed." -ForegroundColor Yellow; return
        }
    }
}
if ($Action -eq 'WeeklyDrafts' -and $PeriodEnd -and $PeriodEnd -notmatch '^\d{4}-\d{2}-\d{2}$') { Write-Host '-PeriodEnd must be yyyy-MM-dd (or leave it out).' -ForegroundColor Yellow; return }

# ---------------------------------------------------------------- svc_DSApps: password checked with AD, then a network logon for SQL only
$domain, $user = $ServiceAccount.Split('\', 2)
$cred = Get-Credential -UserName $ServiceAccount -Message "$ServiceAccount password (used only for the SQL connection to $Server)"
if (-not $cred) { 'Cancelled - nothing changed.'; return }
$nc = $cred.GetNetworkCredential()
Add-Type -AssemblyName System.DirectoryServices.AccountManagement
try {
    $ctx  = New-Object System.DirectoryServices.AccountManagement.PrincipalContext('Domain', $domain)
    $acct = [System.DirectoryServices.AccountManagement.UserPrincipal]::FindByIdentity($ctx, $user)
    if ($acct -and $acct.IsAccountLockedOut()) { Write-Host "$ServiceAccount is LOCKED OUT - nothing changed." -ForegroundColor Red; return }
    if (-not $ctx.ValidateCredentials($user, $nc.Password)) { Write-Host 'PASSWORD REJECTED by AD - nothing changed (failed attempts count towards lockout).' -ForegroundColor Red; return }
    Write-Host 'Password OK' -ForegroundColor Green
} catch { Write-Host "Could not check the password with AD ($($_.Exception.Message)) - trying the SQL logon directly." -ForegroundColor Yellow }
if (-not ('IcarNetCred' -as [type])) { Add-Type @'
using System; using System.Runtime.InteropServices;
public class IcarNetCred {
  [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
  public static extern bool LogonUser(string user, string domain, string pass, int type, int provider, out IntPtr token);
  [DllImport("kernel32.dll")] public static extern bool CloseHandle(IntPtr h);
}
'@ }
$tok = [IntPtr]::Zero
if (-not [IcarNetCred]::LogonUser($user, $domain, $nc.Password, 9, 3, [ref]$tok)) { "LogonUser failed: Win32 error $([Runtime.InteropServices.Marshal]::GetLastWin32Error())"; return }
$nc = $null; $cred = $null
$connStr = "Server=$Server;Database=$Database;Integrated Security=True;TrustServerCertificate=True;Connect Timeout=15;Application Name=ICAR Maaden ($Action)"

function Get-Table([System.Data.SqlClient.SqlConnection]$cn, [string]$sql, [hashtable]$p = @{}, $tx = $null) {
    $cmd = $cn.CreateCommand(); $cmd.CommandText = $sql; $cmd.CommandTimeout = 600; if ($tx) { $cmd.Transaction = $tx }
    foreach ($k in $p.Keys) { [void]$cmd.Parameters.AddWithValue($k, $(if ($null -eq $p[$k]) { [DBNull]::Value } else { $p[$k] })) }
    $t = New-Object System.Data.DataTable; $t.Load($cmd.ExecuteReader()); return ,$t
}
function Show([System.Data.DataTable]$t) { $t | Format-Table -AutoSize | Out-String -Width 220 | Write-Host }

$preflight = @"
SET NOCOUNT ON;
DECLARE @r TABLE (Item nvarchar(200), Result nvarchar(400));
INSERT @r SELECT N'Connected as', SUSER_SNAME();
INSERT @r SELECT N'Database', DB_NAME() + N' on ' + @@SERVERNAME + N' (compatibility ' + CAST((SELECT compatibility_level FROM sys.databases WHERE database_id = DB_ID()) AS nvarchar(5)) + N')';
INSERT @r SELECT N'Can create tables / procedures', CASE WHEN IS_MEMBER('db_owner') = 1 OR (HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'CREATE TABLE') = 1 AND HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'CREATE PROCEDURE') = 1 AND HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'ALTER ANY SCHEMA') = 1) THEN N'yes' ELSE N'NO - needs db_owner (or db_ddladmin + db_datawriter) on ' + DB_NAME() END;
INSERT @r SELECT N'AI user list (dbo.AI_UserList)', CASE WHEN OBJECT_ID(N'dbo.AI_UserList') IS NULL THEN N'NOT FOUND - is this the Asset Intellect portal database?' ELSE CAST((SELECT COUNT(*) FROM dbo.AI_UserList) AS nvarchar(10)) + N' users' END;
INSERT @r SELECT N'AMP-III alarms ([`$alarmDb].dbo._MaadenAMP3_DCS_ProcessAlarmsAMP3_2)', CASE WHEN OBJECT_ID(N'[`$alarmDb].dbo.[_MaadenAMP3_DCS_ProcessAlarmsAMP3_2]') IS NULL THEN N'NOT FOUND / no access' ELSE N'found' END;
INSERT @r SELECT N'PAP alarms ([`$alarmDb].dbo._Maaden_DCS_ProcessAlarms_1)', CASE WHEN OBJECT_ID(N'[`$alarmDb].dbo.[_Maaden_DCS_ProcessAlarms_1]') IS NULL THEN N'NOT FOUND / no access' ELSE N'found' END;
INSERT @r SELECT N'ICAR already installed', CASE WHEN OBJECT_ID(N'dbo.ICAR_Alarm_Record','U') IS NULL THEN N'no (fresh install)' ELSE N'yes - ' + CAST((SELECT COUNT(*) FROM dbo.ICAR_Alarm_Record) AS nvarchar(10)) + N' ICARs (kept; objects are refreshed)' END;
SELECT * FROM @r;
"@

$imp = ([Security.Principal.WindowsIdentity]::new($tok)).Impersonate()
try {
    [System.Data.SqlClient.SqlConnection]::ClearAllPools()
    $cn = New-Object System.Data.SqlClient.SqlConnection $connStr
    $cn.Open()
    switch ($Action) {
    'Check' {
        $t = Get-Table $cn $preflight.Replace('$alarmDb', $AlarmDatabase)
        Show $t
        if (@($t | Where-Object { $_.Result -cmatch 'NOT|NO -' }).Count) { Write-Host 'Pre-flight found a problem (above). Nothing changed.' -ForegroundColor Red }
        else { Write-Host 'Pre-flight OK - run again with -Action Install.' -ForegroundColor Green }
    }
    'Install' {
        $t = Get-Table $cn $preflight.Replace('$alarmDb', $AlarmDatabase)
        Show $t
        if (@($t | Where-Object { $_.Result -cmatch 'NOT|NO -' }).Count) { Write-Host 'Pre-flight found a problem (above). Nothing changed.' -ForegroundColor Red; break }
        $script  = (Get-Content -LiteralPath (Join-Path $here 'ICAR_Maaden_Install.sql') -Raw -Encoding UTF8).Replace('__ALARM_DB__', $AlarmDatabase)
        $batches = [regex]::Split($script, '(?im)^\s*GO\s*$') | Where-Object { $_.Trim() -ne '' }
        $tx = $cn.BeginTransaction(); $i = 0
        try {
            foreach ($b in $batches) {
                $i++
                $cmd = $cn.CreateCommand(); $cmd.Transaction = $tx; $cmd.CommandTimeout = 600; $cmd.CommandText = $b
                [void]$cmd.ExecuteNonQuery()
            }
            $tx.Commit()
            Write-Host "Installed: $($batches.Count) of $($batches.Count) batches committed." -ForegroundColor Green
        } catch {
            try { $tx.Rollback() } catch {}
            $first = ($batches[$i-1] -split "`n" | Where-Object { $_.Trim() -ne '' } | Select-Object -First 2) -join ' | '
            Write-Host "FAILED in batch $i of $($batches.Count) - nothing changed (everything rolled back)." -ForegroundColor Red
            Write-Host "Batch starts: $first"
            Write-Host "Error: $($_.Exception.GetBaseException().Message)"
            break
        }
        # the installed code must be byte-identical to the tested ENG build (CR/LF ignored)
        $expected = Get-Content -LiteralPath (Join-Path $here 'ICAR_Maaden_Hashes.json') -Raw | ConvertFrom-Json
        $live = Get-Table $cn @"
SELECT o.name, LEFT(CONVERT(char(64), HASHBYTES('SHA2_256', LTRIM(RTRIM(REPLACE(REPLACE(m.definition, NCHAR(13), N''), NCHAR(10), N'')))), 2), 16) AS h
FROM sys.sql_modules m JOIN sys.objects o ON o.object_id = m.object_id
WHERE o.name LIKE 'ICAR[_]Alarm%' OR o.name LIKE 'trg[_]ICAR[_]Alarm%'
"@
        $same = 0; $diff = @()
        foreach ($p in $expected.PSObject.Properties) {
            $row = $live | Where-Object { $_.name -eq $p.Name }
            if ($row -and $row.h -eq $p.Value) { $same++ } else { $diff += $p.Name }
        }
        if ($diff.Count -eq 0) { Write-Host "Code check: $same of $same procedures / views / functions / triggers identical to the tested ENG build." -ForegroundColor Green }
        else { Write-Host "Code check: $same identical, different: $($diff -join ', ')" -ForegroundColor Yellow }
        Show (Get-Table $cn @"
SELECT o.name AS [Object], o.type_desc AS [Type],
       CASE o.type WHEN 'U' THEN (SELECT SUM(p.rows) FROM sys.partitions p WHERE p.object_id = o.object_id AND p.index_id IN (0,1)) END AS [Rows]
FROM sys.objects o WHERE (o.name LIKE 'ICAR[_]Alarm[_]%' OR o.name LIKE 'trg[_]ICAR[_]Alarm%') AND o.type IN ('U','V','P','FN','IF','TR','SN')
ORDER BY o.type_desc, o.name;
"@)
        Write-Host 'Next: -Action SyncUsers, import the pages and scheduled tasks, then -Action Links and -Action WeeklyDrafts.' -ForegroundColor Cyan
    }
    'Links' {
        $tx = $cn.BeginTransaction()
        $set = [ordered]@{ DraftsPageUrl = $DraftsUrl; OwnerPageUrl = $MyTasksUrl; OpenTasksPageUrl = $OpenIcarsUrl; PortalUrl = $OpenIcarsUrl }
        foreach ($k in $set.Keys) {
            $cmd = $cn.CreateCommand(); $cmd.Transaction = $tx
            $cmd.CommandText = 'UPDATE dbo.ICAR_Alarm_Config SET Value = @v WHERE Name = @n; IF @@ROWCOUNT = 0 INSERT dbo.ICAR_Alarm_Config (Name, Value) VALUES (@n, @v);'
            [void]$cmd.Parameters.AddWithValue('@n', $k); [void]$cmd.Parameters.AddWithValue('@v', $set[$k]); [void]$cmd.ExecuteNonQuery()
        }
        $tx.Commit()
        Show (Get-Table $cn "SELECT Name, Value FROM dbo.ICAR_Alarm_Config WHERE Name IN (N'DraftsPageUrl', N'OwnerPageUrl', N'OpenTasksPageUrl', N'PortalUrl', N'NotificationsEnabled', N'EnforceRoles') ORDER BY Name")
        Write-Host 'E-mail links saved.' -ForegroundColor Green
    }
    'WeeklyDrafts' {
        $pe = $null; if ($PeriodEnd) { $pe = [datetime]::ParseExact($PeriodEnd, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) }
        Write-Host 'Screening the alarm data (can take a few minutes)...'
        $t = Get-Table $cn @"
SET NOCOUNT ON;
DECLARE @o TABLE (ID int);
INSERT dbo.ICAR_Alarm_Run (RunType, PeriodEnd, CreatedBy) OUTPUT inserted.ID INTO @o VALUES (N'Weekly', @pe, N'ICAR-Maaden.ps1');
SELECT r.ID AS Run, r.Status, r.Message FROM dbo.ICAR_Alarm_Run r JOIN @o o ON o.ID = r.ID;
"@ @{ '@pe' = $pe }
        Show $t
        Show (Get-Table $cn "SELECT Site, COUNT(*) AS Drafts FROM dbo.ICAR_Alarm_Record WHERE Status = N'Draft' GROUP BY Site ORDER BY Site")
    }
    'SyncUsers' {
        # the scheduler script does the AD read + SQL merge; it runs here on this thread, so SQL (and LDAP) go as the service account
        $sched = Join-Path $here 'Invoke-IcarScheduler.ps1'
        if (-not (Test-Path $sched)) { Write-Host 'Invoke-IcarScheduler.ps1 must be in the same folder.' -ForegroundColor Red; break }
        & $sched -Mode SyncUsers -SqlServer $Server -Database $Database -LogFolder (Join-Path $here 'Logs') | ForEach-Object { Write-Host $_ }
        Show (Get-Table $cn "SELECT COUNT(*) AS [Domain users in the owner list], SUM(CASE WHEN EmailAddress IS NOT NULL THEN 1 ELSE 0 END) AS [with e-mail], MAX(SyncedOn) AS [Last sync] FROM dbo.ICAR_Alarm_Directory WHERE Enabled = 1")
        Show (Get-Table $cn "SELECT COUNT(*) AS [Owner drop-down entries (AI users + domain users)] FROM dbo.ICAR_Alarm_Owner_V")
    }
    'Status' {
        Show (Get-Table $cn "SELECT Site, Status, COUNT(*) AS ICARs FROM dbo.ICAR_Alarm_Record GROUP BY Site, Status ORDER BY Site, Status")
        Show (Get-Table $cn "SELECT TOP (5) ID, RunType, PeriodEnd, Status, CreatedOn, Message FROM dbo.ICAR_Alarm_Run ORDER BY ID DESC")
        Show (Get-Table $cn "SELECT TOP (10) ID, Code, Subject, QueuedOn FROM dbo.ICAR_Alarm_MailQueue_V ORDER BY ID DESC")
        Show (Get-Table $cn "SELECT COUNT(*) AS [Domain users in owner list], MAX(SyncedOn) AS [Last directory sync] FROM dbo.ICAR_Alarm_Directory WHERE Enabled = 1")
        Show (Get-Table $cn "SELECT Name, Value FROM dbo.ICAR_Alarm_Config WHERE Name IN (N'DraftsPageUrl', N'OwnerPageUrl', N'OpenTasksPageUrl', N'NotificationsEnabled', N'EnforceRoles', N'ReminderDays', N'DirectorySync', N'DirectoryDomain', N'DirectorySearchRoot') ORDER BY Name")
    }
    }
    $cn.Close()
} catch {
    Write-Host "ERROR: $($_.Exception.GetBaseException().Message)" -ForegroundColor Red
} finally {
    $imp.Undo(); [IcarNetCred]::CloseHandle($tok) | Out-Null
}
