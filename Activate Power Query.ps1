# Requires Windows desktop Excel with Power Query. Builds a NEW copy, never the original.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot 'Excel_Power_Query_Portfolio.xlsx'
if (!(Test-Path -LiteralPath $src)) { throw 'Keep all extracted files together.' }
$out = Join-Path $PSScriptRoot ('Excel_Power_Query_Connected_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.xlsx')
$expected = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'Validation_Expected.json') -Raw | ConvertFrom-Json
$excel = $null; $workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Open($src,0,$true)
    foreach ($q in @('StageSales','CleanSales','QualityLog')) {
        $m = Get-Content -LiteralPath (Join-Path $PSScriptRoot ($q+'.m')) -Raw
        [void]$workbook.Queries.Add($q,$m,'Fictional portfolio transformation')
    }
    function Connect-Query([string]$sheetName,[string]$queryName,[string]$tableName) {
        $ws = $workbook.Worksheets.Item($sheetName)
        if ($ws.ListObjects.Count -ne 1) { throw "Unexpected table layout: $sheetName" }
        # Unlist then clear contents: keeps the sheet and existing formula references intact.
        [void]$ws.ListObjects.Item(1).Unlist()
        [void]$ws.Range('A6:N10006').ClearContents()
        $conn = 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=' + $queryName + ';Extended Properties=""'
        $lo = $ws.ListObjects.Add(0,$conn,$false,1,$ws.Range('A6'))
        $lo.Name = $tableName
        $lo.TableStyle = 'TableStyleMedium2'
        $qt = $lo.QueryTable
        $qt.CommandType = 2
        $qt.CommandText = @(('SELECT * FROM [' + $queryName + ']'))
        $qt.BackgroundQuery = $false
        $qt.RefreshOnFileOpen = $false
        $qt.PreserveFormatting = $true
        $qt.AdjustColumnWidth = $false
        if (!$qt.Refresh($false)) {throw "Query did not refresh: $queryName"}
        return $lo
    }
    $sales = Connect-Query 'Clean Sales' 'CleanSales' 'CleanSalesOutput'
    $audit = Connect-Query 'Quality Log' 'QualityLog' 'QualityLogOutput'
    [void]$workbook.RefreshAll()
    [void]$excel.CalculateUntilAsyncQueriesDone()
    [void]$excel.CalculateFull()
    $dashboard = $workbook.Worksheets.Item('Dashboard')
    $detail = $workbook.Worksheets.Item('KPI Detail')
    if ($sales.ListRows.Count -ne $expected.accepted -or $audit.ListRows.Count -ne $expected.raw_rows) {throw 'Baseline row counts do not reconcile.'}
    if ([math]::Abs([double]$dashboard.Range('A7').Value2 - [double]$expected.net_sales) -gt 0.01) {throw 'Baseline net sales do not reconcile.'}
    $netReturn = [double]$excel.WorksheetFunction.Sum($sales.ListColumns.Item('Return Value').DataBodyRange)
    if ([math]::Abs($netReturn - [double]$expected.return_value) -gt 0.01) {throw 'Baseline return value does not reconcile.'}
    if ([int]$detail.Range('L8').Value2 -ne $expected.duplicates -or [int]$detail.Range('L9').Value2 -ne $expected.cancelled -or [int]$detail.Range('L10').Value2 -ne $expected.review) {throw 'Baseline quality decisions do not reconcile.'}
    $rawTable = $workbook.Worksheets.Item('Raw Sales').ListObjects.Item('RawSales')
    $test = $rawTable.ListRows.Add()
    for ($i=0; $i -lt 10; $i++) { $test.Range.Cells.Item(1,$i+1).Value2 = [string]$expected.test_row[$i] }
    [void]$workbook.RefreshAll()
    [void]$excel.CalculateUntilAsyncQueriesDone()
    [void]$excel.CalculateFull()
    if ($sales.ListRows.Count -ne $expected.expected_after_refresh.accepted -or $audit.ListRows.Count -ne $expected.expected_after_refresh.raw_rows) {throw 'Refresh test row counts failed.'}
    if ([math]::Abs([double]$dashboard.Range('A7').Value2 - [double]$expected.expected_after_refresh.net_sales) -gt 0.01) {throw 'Refresh test sales failed.'}
    $netReturn = [double]$excel.WorksheetFunction.Sum($sales.ListColumns.Item('Return Value').DataBodyRange)
    if ([math]::Abs($netReturn - [double]$expected.expected_after_refresh.return_value) -gt 0.01) {throw 'Refresh test return value failed.'}
    [void]$test.Delete()
    [void]$workbook.RefreshAll()
    [void]$excel.CalculateUntilAsyncQueriesDone()
    [void]$excel.CalculateFull()
    if ($sales.ListRows.Count -ne $expected.accepted -or [math]::Abs([double]$dashboard.Range('A7').Value2-[double]$expected.net_sales) -gt 0.01) {throw 'Reversion check failed.'}
    $workbook.Worksheets.Item('Clean Sales').Range('A2').Value2 = 'Native Power Query output | validated and refresh tested | fictional data'
    $workbook.Worksheets.Item('Dashboard').Range('A37').Value2 = 'Portfolio demonstration | fictional data | native Power Query Refresh All verified at baseline, after append, and after removal.'
    $workbook.Worksheets.Item('Read Me').Range('C9').Value2 = 'Native query setup and refresh test completed on desktop Excel. Source, clean result, and quality trail reconciled.'
    $dashboard.Activate()
    $workbook.SaveAs($out,51)
    Write-Host "PASS: baseline, append and rollback. Saved $out"
    $log = [ordered]@{status='PASS'; workbook=$out; baseline_accepted=$expected.accepted; baseline_sales=$expected.net_sales; append_accepted=$expected.expected_after_refresh.accepted; append_sales=$expected.expected_after_refresh.net_sales; checked=(Get-Date -Format o)}
    $log | ConvertTo-Json | Set-Content -LiteralPath ($out+'.validation.json') -Encoding UTF8
} finally {
    if ($null -ne $workbook) {$workbook.Close($false)}
    if ($null -ne $excel) {$excel.Quit()}
    if ($null -ne $workbook) {[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($workbook)}
    if ($null -ne $excel) {[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

