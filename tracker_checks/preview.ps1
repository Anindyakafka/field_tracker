$ErrorActionPreference='Stop'
$ea=New-Object -ComObject Excel.Application
$ea.Visible=$false
$ea.DisplayAlerts=$false
try {
$bk=$ea.Workbooks.Open((Join-Path $PSScriptRoot 'output\Bihar_Asset_Audit_Example.xlsx'),0,$true)
$sh=$bk.Worksheets.Item('Audit Progress by Type')
$sh.PageSetup.PrintArea='A1:AP28'
$sh.PageSetup.Zoom=$false
$sh.PageSetup.FitToPagesWide=1
$sh.PageSetup.FitToPagesTall=1
$sh.ExportAsFixedFormat(0,(Join-Path $PSScriptRoot 'output\preview.pdf'))
$bk.Close($false)
} finally { $ea.Quit() }
