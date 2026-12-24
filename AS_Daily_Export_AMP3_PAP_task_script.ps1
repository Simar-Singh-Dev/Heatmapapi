<#
  Alarm Sentinel daily export - inline script for the Asset Intellect Scheduling Engine PowerShell action
  (task 'Alarm Sentinel - Daily Export (AMP3)' - now exports AMP-III and PAP). One CSV per site day per plant, each plant into its own folder,
  which the plant's File Viewer configuration points at:
     AMP-III -> C:\File Viewers\Alarm Sentinel Exports\AMP3   (File Viewer 'AMP-III Daily Alarm Exports')
     PAP     -> C:\File Viewers\Alarm Sentinel Exports\PAP    (File Viewer 'PAP Daily Alarm Exports')
  Catch-up: every finished day (site time) that has alarms and no file yet is exported, so a missed run fills itself in.
  Read-only on SQL (Windows authentication = the scheduling engine's service account). No passwords.
  Log: <ExportFolder>\_logs\AS_Daily_Export.log   Files: <FilePrefix>_yyyy-MM-dd.csv (UTF-8 with BOM, opens in Excel)
#>
# ---------------- settings (Ma'aden: alarm DB ASPortal on DC3-DBAS-LOBA, engine account MAADEN\svc_DSApps) ----------------
$SqlServer     = 'DC3-DBAS-LOBA'
$Database      = 'ASPortal'
$Sites = @(
  @{ Name = 'AMP3'; Table = '_MaadenAMP3_DCS_ProcessAlarmsAMP3_2'; ExportFolder = 'C:\File Viewers\Alarm Sentinel Exports\AMP3'; FilePrefix = 'Maaden_AMP3_Alarms' },
  @{ Name = 'PAP';  Table = '_Maaden_DCS_ProcessAlarms_1';         ExportFolder = 'C:\File Viewers\Alarm Sentinel Exports\PAP';  FilePrefix = 'Maaden_PAP_Alarms' }
)
$SiteTimeZone  = 'Arab Standard Time'          # Alarm Sentinel TimeStamp is site time
$CatchUpDays   = 120                           # how far back to look for days without a file
$SettleMinutes = 60                            # a day is exported only once it ended this long ago (late ingest rows)
$MinRowsPerDay = 10                            # skip near-empty days (e.g. a single row at midnight)
$KeepDays      = 0                             # delete files older than N days (0 = keep all)
# Columns in the file: 'TableColumn=Header' (same headings as the Alarm Sentinel export)
$Columns = 'TimeStamp=TimeStamp', 'Source=TAG', 'Data=Message', 'Description=Description', 'Condition=Condition',
           'Operator=Operator', 'ActiveState=Active State', 'AckState=Ack State', 'AckRequired=Ack Required',
           'Priority=Priority', 'IsStanding=IsStanding', 'IsStale=IsStale', 'IsChattering=IsChattering',
           'IsFleeting=IsFleeting', 'TagKey=TagKey',
           'EventType=Event Type', 'SubCondition=Sub Condition', 'EventCategory=Event Category', 'Severity=Severity', 'Quality=Quality'
# columns that are not in the table are skipped (logged once per run)
# ------------------------------------------

$ErrorActionPreference = 'Stop'
$Inv = [Globalization.CultureInfo]::InvariantCulture
$LogFile = $null
function Log([string]$m, [string]$lvl = 'INFO') {
  $l = '{0} {1,-5} {2}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $lvl, $m
  Write-Output $l
  if ($LogFile) { try { Add-Content -Path $LogFile -Value $l -Encoding UTF8 } catch { } }
}
function Csv($v) {
  if ($null -eq $v -or $v -is [DBNull]) { return '' }
  if ($v -is [datetime]) { $s = $v.ToString('yyyy-MM-dd HH:mm:ss', $Inv) }
  elseif ($v -is [bool]) { $s = if ($v) { 'True' } else { 'False' } }
  elseif ($v -is [IFormattable]) { $s = $v.ToString($null, $Inv) }
  else { $s = [string]$v }
  if ($s.IndexOfAny([char[]]@(',', '"', "`r", "`n")) -ge 0 -or $s.Length -ne $s.Trim().Length) { return '"' + $s.Replace('"', '""') + '"' }
  $s
}
$br = { param($n) '[' + ([string]$n).Replace(']', ']]') + ']' }

function Export-Site([string]$Name, [string]$Table, [string]$ExportFolder, [string]$FilePrefix) {
$LogFile = Join-Path $ExportFolder '_logs\AS_Daily_Export.log'
if (-not (Test-Path -LiteralPath $ExportFolder)) {
  try { New-Item -Path $ExportFolder -ItemType Directory -Force | Out-Null }
  catch { throw "$Name export folder $ExportFolder does not exist and could not be created ($($_.Exception.Message)) - run Create-PAP-FileViewer-Folder.ps1 on this server first" }
}
$cn = $null; $written = 0; $failed = 0
try {
  New-Item (Join-Path $ExportFolder '_logs') -ItemType Directory -Force | Out-Null
  $stage = Join-Path $ExportFolder '_staging'; New-Item $stage -ItemType Directory -Force | Out-Null
  $siteNow = [TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([DateTime]::UtcNow, $SiteTimeZone)
  $today = $siteNow.AddMinutes(-$SettleMinutes).Date    # days before this are finished and settled
  Log "[$Name] start as $([Security.Principal.WindowsIdentity]::GetCurrent().Name): $SqlServer/$Database/$Table -> $ExportFolder (site today $($today.ToString('yyyy-MM-dd')))"

  $cn = New-Object Data.SqlClient.SqlConnection "Server=$SqlServer;Database=$Database;Integrated Security=True;TrustServerCertificate=True;Application Name=AS_Daily_Export"
  $cn.Open()

  # days that have alarms, finished in site time, within the catch-up window
  $cmd = $cn.CreateCommand(); $cmd.CommandTimeout = 600
  $cmd.CommandText = "SELECT CAST([TimeStamp] AS date) AS d, COUNT(*) AS n FROM dbo.$(& $br $Table) WITH (NOLOCK) WHERE [TimeStamp] >= @From AND [TimeStamp] < @To GROUP BY CAST([TimeStamp] AS date) ORDER BY 1"
  [void]$cmd.Parameters.Add('@From', [Data.SqlDbType]::DateTime2); $cmd.Parameters['@From'].Value = $today.AddDays(-$CatchUpDays)
  [void]$cmd.Parameters.Add('@To', [Data.SqlDbType]::DateTime2);   $cmd.Parameters['@To'].Value = $today
  $days = New-Object Data.DataTable; $days.Load($cmd.ExecuteReader())

  # only the columns this table really has
  $cc = $cn.CreateCommand(); $cc.CommandText = "SELECT c.name FROM sys.columns c WHERE c.object_id = OBJECT_ID(@t)"
  [void]$cc.Parameters.Add('@t', [Data.SqlDbType]::NVarChar, 300); $cc.Parameters['@t'].Value = 'dbo.' + (& $br $Table)
  $have = New-Object Collections.Generic.List[string]; $rr = $cc.ExecuteReader(); while ($rr.Read()) { $have.Add($rr.GetString(0)) }; $rr.Close()
  if ($have.Count -eq 0) { throw "table dbo.$Table not found in $Database (or no read access for this account)" }
  $use = @($Columns | Where-Object { $have -contains $_.Split('=')[0] })
  $skip = @($Columns | Where-Object { $have -notcontains $_.Split('=')[0] } | ForEach-Object { $_.Split('=')[0] })
  if ($skip.Count) { Log ("columns not in the table (skipped): " + ($skip -join ', ')) }
  if ($have -notcontains 'TimeStamp') { throw "dbo.$Table has no [TimeStamp] column" }
  $order = if ($have -contains 'ID') { '[TimeStamp], [ID]' } else { '[TimeStamp]' }
  $sel = ($use | ForEach-Object { & $br ($_.Split('=')[0]) }) -join ', '
  $hdr = ($use | ForEach-Object { Csv ($_.Split('=', 2)[1]) }) -join ','
  $sql = "SELECT $sel FROM dbo.$(& $br $Table) WITH (NOLOCK) WHERE [TimeStamp] >= @From AND [TimeStamp] < @To ORDER BY $order"

  foreach ($r in $days.Rows) {
    $day = ([datetime]$r.d).Date
    $name = '{0}_{1}.csv' -f $FilePrefix, $day.ToString('yyyy-MM-dd')
    $final = Join-Path $ExportFolder $name
    if (Test-Path $final) { continue }
    if ([int]$r.n -lt $MinRowsPerDay) { Log "$($day.ToString('yyyy-MM-dd')): only $($r.n) row(s) - skipped"; continue }
    try {
      $tmp = Join-Path $stage $name; $n = 0; $sw = [Diagnostics.Stopwatch]::StartNew()
      $c2 = $cn.CreateCommand(); $c2.CommandText = $sql; $c2.CommandTimeout = 1800
      [void]$c2.Parameters.Add('@From', [Data.SqlDbType]::DateTime2); $c2.Parameters['@From'].Value = $day
      [void]$c2.Parameters.Add('@To', [Data.SqlDbType]::DateTime2);   $c2.Parameters['@To'].Value = $day.AddDays(1)
      $w = New-Object IO.StreamWriter($tmp, $false, (New-Object Text.UTF8Encoding($true))); $rd = $null
      try {
        $w.WriteLine($hdr); $rd = $c2.ExecuteReader()
        $fc = $rd.FieldCount; $vals = New-Object object[] $fc; $parts = New-Object string[] $fc
        while ($rd.Read()) { [void]$rd.GetValues($vals); for ($j = 0; $j -lt $fc; $j++) { $parts[$j] = Csv $vals[$j] }; $w.WriteLine([string]::Join(',', $parts)); $n++ }
      } finally { if ($rd) { $rd.Close() }; $w.Close() }
      Move-Item -Path $tmp -Destination $final -Force
      $written++
      Log ("{0}: {1:N0} rows -> {2} ({3:N0} KB, {4:N1} s)" -f $day.ToString('yyyy-MM-dd'), $n, $name, ((Get-Item $final).Length / 1KB), $sw.Elapsed.TotalSeconds)
    } catch { $failed++; Log "$($day.ToString('yyyy-MM-dd')) FAILED: $($_.Exception.Message)" 'ERROR' }
  }

  if ($KeepDays -gt 0) {
    Get-ChildItem $ExportFolder -File -Filter "$($FilePrefix)_*.csv" | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-$KeepDays) } |
      ForEach-Object { Remove-Item $_.FullName -Force; Log "removed $($_.Name) (older than $KeepDays days)" }
  }
} catch {
  $failed++; Log "FAILED (line $($_.InvocationInfo.ScriptLineNumber)): $($_.Exception.Message)" 'ERROR'
} finally { if ($cn) { $cn.Close() } }
Log "[$Name] done: $written file(s) written, $failed failure(s)" $(if ($failed) { 'ERROR' } else { 'INFO' })
$script:total += $failed
}

# ---------------- run every site; one site failing does not stop the others ----------------
$script:total = 0
foreach ($s in $Sites) {
  try { Export-Site -Name $s.Name -Table $s.Table -ExportFolder $s.ExportFolder -FilePrefix $s.FilePrefix }
  catch { $script:total++; Write-Output "$($s.Name) FAILED: $($_.Exception.Message)" }
}
if ($script:total) { throw "Alarm Sentinel export: $($script:total) failure(s) - see the _logs folder of each site" }
