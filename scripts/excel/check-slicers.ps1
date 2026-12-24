# Opens workbooks in the installed Microsoft Excel (own hidden instance) and prints what Excel makes of
# their slicers and timelines: whether it had to repair the file, every cache with its connections and
# items, every view, and what is left of tables and PivotTables after the filters. With -Try it also
# chooses the first item of each slicer and a quarter in each timeline, to show that they filter.
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel/check-slicers.ps1 [-Try] file1.xlsx [file2.xlsx ...]
param([switch]$Try, [Parameter(Mandatory = $true, ValueFromRemainingArguments = $true)][string[]]$Files)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$bad = 0
function Left($wb) {
  foreach ($s in $wb.Worksheets) {
    foreach ($lo in $s.ListObjects) { $n = 0; if ($lo.DataBodyRange) { foreach ($r in $lo.DataBodyRange.Rows) { if (-not $r.EntireRow.Hidden) { $n++ } } }; "    table $($lo.Name): $n of $($lo.ListRows.Count) rows" }
    foreach ($p in $s.PivotTables()) { if ($p.DataFields().Count) { $b = $p.DataBodyRange; "    $($s.Name)!$($p.Name): total $($b.Cells($b.Rows.Count, $b.Columns.Count).Value2)" } }
  }
}
function Caches($wb) {
  foreach ($c in $wb.SlicerCaches) {
    $to = if ($c.List) { "table $($c.ListObject.Name)" } else { @(foreach ($p in $c.PivotTables) { "$($p.Parent.Name)!$($p.Name)" }) -join ', ' }
    if ($c.SlicerCacheType -eq 2) { $t = $c.TimelineState; $what = if ($t.FilterType -eq 35) { "$(([datetime]$t.StartDate).ToString('yyyy-MM-dd'))..$(([datetime]$t.EndDate).ToString('yyyy-MM-dd'))" } else { "all ($($t.FilterType))" } }
    else { $what = "sort $($c.SortItems) lists $([int]$c.SortUsingCustomLists) cross $($c.CrossFilterType): " + (@(foreach ($i in $c.SlicerItems) { "$(if ($i.Selected) { '+' } else { '-' })$($i.Caption)$(if (-not $i.HasData) { '?' })" }) -join ' ') }
    "  $($c.Name) <$($c.SourceName)> [$to] $what"
    foreach ($s in $c.Slicers) { $x = "    view '$($s.Name)' '$($s.Caption)' $($s.Style.Name) on $($s.Parent.Name) header $([int]$s.DisplayHeader) at $([math]::Round($s.Left)),$([math]::Round($s.Top)) $([math]::Round($s.Width))x$([math]::Round($s.Height))"; if ($c.SlicerCacheType -eq 2) { $x += " level $($s.TimelineViewState.Level)" } else { $x += " columns $($s.NumberOfColumns)" }; $x }
  }
}
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $xl.EnableEvents = $false
  foreach ($f in $Files) {
    $path = (Resolve-Path -LiteralPath $f).Path
    $since = Get-Date
    "== $path"
    try {
      $wb = $xl.Workbooks.Open($path, 0, $true)
      $log = Get-ChildItem $env:TEMP -Filter 'error*.xml' -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -ge $since } | Select-Object -Last 1
      if ($wb.Name -match '\[Repaired\]' -or $log) { $bad++; "  REPAIRED"; if ($log) { Get-Content -Raw $log.FullName } } else { '  opened without repair' }
      Caches $wb
      Left $wb
      if ($Try) {
        foreach ($c in $wb.SlicerCaches) {
          try {
            if ($c.SlicerCacheType -eq 2) { [void]$c.TimelineState.SetFilterDateRange('2023-04-01', '2023-06-30') } else { $k = 0; $c.ClearManualFilter(); foreach ($i in $c.SlicerItems) { if ($k++) { $i.Selected = $false } } }
            "  $($c.Name) filtered"
          } catch { $bad++; "  FAIL $($c.Name): $($_.Exception.Message)" }
        }
        Left $wb
        foreach ($s in $wb.Worksheets) { foreach ($p in $s.PivotTables()) { try { [void]$p.RefreshTable() } catch { $bad++; "  FAIL refresh $($p.Name): $($_.Exception.Message)" } } }
        '  refreshed'
        Left $wb
      }
      $wb.Close($false)
    } catch { $bad++; "  ERROR $($_.Exception.Message)" }
  }
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  # Only the instance started here, never one the user has open.
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
if ($bad) { exit 1 }
