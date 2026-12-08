param([switch]$IncludeTests)
$ErrorActionPreference = 'Stop'
$trackerRoot = Split-Path -Parent $PSScriptRoot
$trackerFiles = @('output\Odisha_Asset_Audit_Tracker.xlsx','output\Bihar_Asset_Audit_Example.xlsx')
if ($IncludeTests) { $trackerFiles += @('tests\artifacts\validation_fixture.xlsx','tests\artifacts\odisha_main_scope.xlsx') }
$excelAudit = New-Object -ComObject Excel.Application
$excelAudit.Visible = $false
$excelAudit.DisplayAlerts = $false
$excelAudit.AskToUpdateLinks = $false
$excelAudit.AutomationSecurity = 3
try {
  foreach ($auditRelative in $trackerFiles) {
    $auditPath = Join-Path $trackerRoot $auditRelative
    if (-not (Test-Path -LiteralPath $auditPath)) { throw "Missing workbook: $auditPath" }
    $auditBook = $null
    try {
      $auditBook = $excelAudit.Workbooks.Open($auditPath, 0, $false)
      $excelAudit.CalculateFullRebuild()
      $auditBook.Save()
      Write-Output ($auditRelative + ': submissions=' + $auditBook.Worksheets.Item('Audit Progress by Type').Range('G7').Text + ', target=' + $auditBook.Worksheets.Item('Audit Progress by Type').Range('G8').Text)
    } finally {
      if ($null -ne $auditBook) { $auditBook.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($auditBook) }
    }
  }
} finally {
  $excelAudit.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excelAudit)
}
