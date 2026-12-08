$ErrorActionPreference='Stop'
$ea=New-Object -ComObject Excel.Application
$ea.Visible=$false
$ea.DisplayAlerts=$false
try {
foreach ($nm in @('excel_probe.xlsx','Odisha_Asset_Audit_Tracker.xlsx')) {
 $fp=Join-Path $PSScriptRoot ('output\'+$nm)
 Write-Output $fp
 try { $bk=$ea.Workbooks.Open($fp); Write-Output 'opened'; $bk.Close($false) } catch { Write-Output $_.Exception.ToString() }
}
} finally { $ea.Quit() }
