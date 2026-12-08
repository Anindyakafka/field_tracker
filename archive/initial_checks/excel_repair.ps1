$ErrorActionPreference='Stop'
$ea=New-Object -ComObject Excel.Application
$ea.Visible=$false
$ea.DisplayAlerts=$false
try {
$fp=Join-Path $PSScriptRoot 'output\Odisha_Asset_Audit_Tracker.xlsx'
$miss=[Type]::Missing
$bk=$ea.Workbooks.Open($fp,0,$false,$miss,$miss,$miss,$miss,$miss,$miss,$miss,$miss,$miss,$miss,$miss,1)
Write-Output 'repaired'
$bk.SaveAs((Join-Path $PSScriptRoot 'output\repair_probe.xlsx'),51)
$bk.Close($false)
} finally { $ea.Quit() }
