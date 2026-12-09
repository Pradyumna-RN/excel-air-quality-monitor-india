<#
.SYNOPSIS
  Unattended refresh of AirQuality.xlsx + a daily CSV snapshot of tblAQ.

.DESCRIPTION
  Optional path from the spec: works only when the PC is on and desktop
  Excel is installed, and only after the queries in queries.m have been
  pasted into the workbook once (AQ_Hourly -> tblAQ, RefreshStamp ->
  Dashboard!F3). Without those queries RefreshAll has nothing to refresh;
  the Python builder (src/build_workbook.py) is the no-Excel path.
  Before scheduling, turn OFF "Enable background refresh" on the AQ_Hourly
  and RefreshStamp queries in Excel — COM RefreshAll waits for foreground
  queries; async queries can make the snapshot silently stale. Test it
  once by hand before scheduling.

  Schedule with Task Scheduler, e.g. daily, if you want one snapshot per
  day for the AQ_History layer in queries.m.

.PARAMETER Workbook
  Path to AirQuality.xlsx. Defaults to AirQuality.xlsx next to this script.
#>
param(
    [string]$Workbook = (Join-Path $PSScriptRoot "AirQuality.xlsx")
)

$ErrorActionPreference = "Stop"
$snapDir = Join-Path $PSScriptRoot "snapshots"
New-Item -ItemType Directory -Force -Path $snapDir | Out-Null
$snapshot = Join-Path $snapDir ("aq_" + (Get-Date -Format "yyyyMMdd") + ".csv")

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Workbook)
    try {
        $wb.RefreshAll()
        $xl.CalculateUntilAsyncQueriesDone()

        # History: values-only CSV snapshot of the loaded table.
        # PasteSpecial -4163 = xlPasteValues.
        $ws  = $wb.Worksheets.Item("Data")
        $tmp = $xl.Workbooks.Add()
        try {
            $ws.ListObjects("tblAQ").Range.Copy() | Out-Null
            $tmp.Worksheets.Item(1).Range("A1").PasteSpecial(-4163) | Out-Null
            $tmp.SaveAs($snapshot, 6)   # 6 = xlCSV
        } finally {
            $tmp.Close($false)
        }

        # Refresh log row (best-effort: never fail a refresh over the log).
        try {
            $logWs = $wb.Worksheets.Item("RefreshLog")
            $tbl = $ws.ListObjects("tblAQ")
            $obsRange = $tbl.ListColumns.Item("IsObserved").Range
            $lr = $logWs.ListObjects("tblRefreshLog").ListRows.Add()
            $lr.Range.Item(1, 1).Value2 = Get-Date
            $lr.Range.Item(1, 1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
            $lr.Range.Item(1, 2).Value2 = $tbl.ListRows.Count
            $lr.Range.Item(1, 3).Value2 = $xl.WorksheetFunction.CountIf($obsRange, 1)
            $lr.Range.Item(1, 4).Value2 = $tbl.ListRows.Count - $xl.WorksheetFunction.CountIf($obsRange, 1)
            $lr.Range.Item(1, 5).Value2 = "refresh.ps1 (Power Query)"
        } catch {
            Write-Warning "Refresh log append skipped: $($_.Exception.Message)"
        }

        $wb.Save()
        Write-Host "Refreshed $Workbook; snapshot -> $snapshot"
    } finally {
        $wb.Close()
    }
} finally {
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
