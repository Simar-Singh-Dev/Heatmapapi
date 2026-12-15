<#
  One-time setup on the customer Asset Intellect server for the AMP-III daily alarm CSV exports.
  Run in an elevated PowerShell on the server that hosts the AI Scheduling Engine and the AI website (Web API).

  What it does (nothing else):
    1. creates the export folder (+ _logs, _staging) used by the scheduling task and the File Viewer
    2. gives the Scheduling Engine service account Modify on that folder (it writes the CSV files)
    3. gives the AI web application pool identities Read on that folder (the File Viewer lists / opens the files)
    (no SQL change: the engine account MAADEN\svc_DSApps already reads ASPortal on DC3-DBAS-LOBA)

  Usage:
    .\Setup-AMP3-DailyExportFolder.ps1                                  # MAADEN\svc_DSApps + the AI IIS app pools, shows what it will do, asks Y/N
    .\Setup-AMP3-DailyExportFolder.ps1 -EngineAccount 'DOMAIN\svc_aiengine' -WebAccounts 'IIS AppPool\AssetIntellect-WebAPI'
#>
param(
  [string]$ExportFolder = 'C:\File Viewers\Alarm Sentinel Exports\AMP3',
  [string]$EngineAccount = 'MAADEN\svc_DSApps',   # the AI scheduling engine account (already reads ASPortal)
  [string[]]$WebAccounts = @()          # empty = every IIS application pool whose name contains 'Asset' or 'AI'
)
$ErrorActionPreference = 'Stop'

if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
  throw 'Run this in an elevated (Run as administrator) PowerShell.'
}

# --- 1. accounts
if (-not $EngineAccount) {
  $svc = Get-CimInstance Win32_Service | Where-Object { ($_.DisplayName + ' ' + $_.Name) -match 'Schedul' -and ($_.DisplayName + ' ' + $_.Name + ' ' + $_.PathName) -match 'Asset ?Intellect|AssetIntellect|\bAI\b' }
  if (@($svc).Count -ne 1) {
    Write-Host 'Scheduling engine service candidates:' -ForegroundColor Yellow
    Get-CimInstance Win32_Service | Where-Object { ($_.DisplayName + ' ' + $_.Name) -match 'Schedul|Asset' } | Format-Table Name, DisplayName, StartName -AutoSize | Out-String | Write-Host
    throw 'Could not pick the scheduling engine service automatically. Re-run with -EngineAccount ''DOMAIN\account''.'
  }
  $EngineAccount = $svc.StartName
  if ($EngineAccount -eq 'LocalSystem') { $EngineAccount = 'NT AUTHORITY\SYSTEM' }
  Write-Host "Scheduling engine service: $($svc.DisplayName)  runs as  $EngineAccount"
}
if (-not $WebAccounts -or $WebAccounts.Count -eq 0) {
  try {
    Import-Module WebAdministration -ErrorAction Stop
    $WebAccounts = @(Get-ChildItem IIS:\AppPools | Where-Object { $_.Name -match 'Asset|AI' } | ForEach-Object {
      if ($_.processModel.identityType -eq 'SpecificUser') { $_.processModel.userName } else { "IIS AppPool\$($_.Name)" } })
  } catch { Write-Host "IIS module not available ($($_.Exception.Message)) - pass -WebAccounts." -ForegroundColor Yellow }
}

Write-Host ''
Write-Host "Folder:        $ExportFolder (+ _logs, _staging)"
Write-Host "Modify for:    $EngineAccount"
Write-Host "Read for:      $(if ($WebAccounts) { $WebAccounts -join '; ' } else { '(none found)' })"
if ((Read-Host 'Apply? (Y/N)') -notmatch '^[Yy]') { Write-Host 'Nothing changed.'; return }

# --- 2. folders + permissions
foreach ($p in @($ExportFolder, (Join-Path $ExportFolder '_logs'), (Join-Path $ExportFolder '_staging'))) { New-Item $p -ItemType Directory -Force | Out-Null }
& icacls.exe $ExportFolder /grant "$($EngineAccount):(OI)(CI)M" | Out-Host
foreach ($a in $WebAccounts) { & icacls.exe $ExportFolder /grant "$($a):(OI)(CI)RX" | Out-Host }

Write-Host 'Next: import the scheduling task JSON (Scheduling > Import), run it once with its Manual Trigger, then open the Daily CSV exports bar on the AMP-III KPI page.' -ForegroundColor Green
