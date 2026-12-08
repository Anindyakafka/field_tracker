$ErrorActionPreference = 'Stop'
$excelAudit = New-Object -ComObject Excel.Application
$excelAudit.Visible = $false
$excelAudit.DisplayAlerts = $false
$excelAudit.AskToUpdateLinks = $false
$excelAudit.AutomationSecurity = 3
try {
  foreach ($auditName in @('Odisha_Asset_Audit_Tracker.xlsx','Bihar_Asset_Audit_Example.xlsx','validation_fixture.xlsx')) {
    $auditPath = Join-Path $PSScriptRoot ('output\' + $auditName)
    $auditBook = $excelAudit.Workbooks.Open($auditPath, 0, $false)
    $excelAudit.CalculateFullRebuild()
    $auditBook.Save()
    Write-Output ($auditName + ': ' + $auditBook.Worksheets.Item('Audit Progress by Type').Range('G7').Text)
    $auditBook.Close($false)
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($auditBook)
  }
} finally {
  $excelAudit.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excelAudit)
}
