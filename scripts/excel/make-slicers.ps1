# Creates workbooks with the installed Microsoft Excel to test slicers, timelines, window layouts and number
# formats of other regions against. Windows only, own hidden instance.
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel/make-slicers.ps1 folder
# slicers.xlsx: table and pivot slicers, several connections, every timeline level, styles, settings
# windows.xlsx: split and frozen panes, two windows, custom views      formats.xlsx: locale codes, system dates
param([Parameter(Mandatory = $true)][string]$Folder)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$dir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Folder)
if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir) }
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$none = [Type]::Missing
function Step($label, [scriptblock]$body) { try { . $body; "ok   $label" } catch { "FAIL $label : $($_.Exception.Message)" } }
function Save($wb, $name) { $p = Join-Path $dir $name; if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Confirm:$false }; $wb.SaveAs($p, 51); $wb.Close($false); "saved $p" }
function AddSheet($wb, $name) { $s = $wb.Worksheets.Add($none, $wb.Worksheets.Item($wb.Worksheets.Count)); $s.Name = $name; return $s }
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  # ---- slicers ----
  $wb = $xl.Workbooks.Add()
  $d = $wb.Worksheets.Item(1); $d.Name = 'Data'
  $regions = 'North', 'South', 'West', 'East'; $reps = 'Ann', 'Bob', 'Cid', 'Dee', 'Eve'; $products = 'Apple', 'Pear', 'Fig', 'Kiwi'
  $n = 60
  $grid = New-Object 'object[,]' ($n + 1), 6
  $head = 'Date', 'Region', 'Rep', 'Product', 'Qty', 'Online'
  for ($c = 0; $c -lt 6; $c++) { $grid[0, $c] = $head[$c] }
  for ($i = 1; $i -le $n; $i++) {
    $grid[$i, 0] = 44936 + ($i * 37) % 700; $grid[$i, 1] = $regions[($i * 3 + [math]::Floor($i / 7)) % 4]; $grid[$i, 2] = $reps[($i * 2 + [math]::Floor($i / 5)) % 5]
    $grid[$i, 3] = $products[($i * 3 + [math]::Floor($i / 4)) % 4]; $grid[$i, 4] = 1 + ($i * 7) % 23; $grid[$i, 5] = ($i % 3 -eq 0)
  }
  $grid[13, 1] = $null
  $d.Range("A1:F$($n + 1)").Value2 = $grid
  $d.Range("A2:A$($n + 1)").NumberFormat = 'yyyy-mm-dd'
  $lo = $d.ListObjects.Add(1, $d.Range("A1:F$($n + 1)"), $none, 1); $lo.Name = 'Sales'
  Step 'table slicer, filtered' { $c = $wb.SlicerCaches.Add2($lo, 'Region'); $s = $c.Slicers.Add($d, $none, 'Region', 'Region', 10, 420, 144, 190); $c.SlicerItems('West').Selected = $false; $c.SlicerItems('East').Selected = $false }
  Step 'table slicer, two columns' { $c = $wb.SlicerCaches.Add2($lo, 'Qty'); $s = $c.Slicers.Add($d, $none, 'Qty', 'How many', 10, 580, 200, 190); $s.NumberOfColumns = 3; $s.Style = 'SlicerStyleDark2'; $s.RowHeight = 18; $c.CrossFilterType = 3 }
  Step 'table slicer, dates' { $c = $wb.SlicerCaches.Add2($lo, 'Date'); $s = $c.Slicers.Add($d, $none, 'Date', 'Date', 220, 420, 144, 190); $s.DisplayHeader = $false; $s.Locked = $false; $c.SortItems = 3 }
  $cache = $wb.PivotCaches().Create(1, 'Sales')
  $p = AddSheet $wb 'Pivots'
  $pt1 = $cache.CreatePivotTable($p.Range('A3'), 'PT1'); $pt1.PivotFields('Region').Orientation = 1; $pt1.PivotFields('Product').Orientation = 2; [void]$pt1.AddDataField($pt1.PivotFields('Qty'), 'Units', -4157)
  $pt2 = $cache.CreatePivotTable($p.Range('A15'), 'PT2'); $pt2.PivotFields('Rep').Orientation = 1; [void]$pt2.AddDataField($pt2.PivotFields('Qty'), 'Units 2', -4157)
  Step 'pivot slicer on two' { $c = $wb.SlicerCaches.Add2($pt1, 'Rep'); [void]$c.PivotTables.AddPivotTable($pt2); $s = $c.Slicers.Add($p, $none, 'Rep', 'Rep', 10, 420, 144, 190); $c.SlicerItems('Bob').Selected = $false }
  Step 'pivot slicer on a row field' { $c = $wb.SlicerCaches.Add2($pt1, 'Region'); $s = $c.Slicers.Add($p, $none, 'Region 1', 'Region', 10, 580, 144, 190); $s.Style = 'SlicerStyleLight4'; $c.SlicerItems('South').Selected = $false; $c.ShowAllItems = $true }
  Step 'timeline months on two' { $c = $wb.SlicerCaches.Add2($pt1, 'Date', $none, 2); [void]$c.PivotTables.AddPivotTable($pt2); $s = $c.Slicers.Add($p, $none, 'When', 'Date', 220, 420, 260, 110); [void]$c.TimelineState.SetFilterDateRange('2023-02-01', '2023-12-31') }
  $k = 0
  foreach ($level in 'Years', 'Quarters', 'Months', 'Days') {
    Step "timeline $level" {
      $t = AddSheet $wb "TL $level"
      $pt = $wb.PivotCaches().Create(1, 'Sales').CreatePivotTable($t.Range('A3'), "PT_$level"); $pt.PivotFields('Rep').Orientation = 1; [void]$pt.AddDataField($pt.PivotFields('Qty'), 'Units', -4157)
      $c = $wb.SlicerCaches.Add2($pt, 'Date', "TL_$level", 2); $s = $c.Slicers.Add($t, $none, "When $level", "By $level", 10, 200, 262, 108)
      $s.TimelineViewState.Level = $k
      if ($level -ne 'Years') { [void]$c.TimelineState.SetFilterDateRange('2023-04-01', '2023-06-30') }
      $s.Style = "TimeSlicerStyleLight$($k + 1)"
      if ($level -eq 'Quarters') { $s.TimelineViewState.ShowHorizontalScrollbar = $false; $s.TimelineViewState.ShowSelectionLabel = $false }
    }
    $k++
  }
  Step 'grouped dates' {
    $t = AddSheet $wb 'Grouped'
    $pt = $wb.PivotCaches().Create(1, 'Sales').CreatePivotTable($t.Range('A3'), 'PT_Grouped'); $pt.PivotFields('Date').Orientation = 1; [void]$pt.AddDataField($pt.PivotFields('Qty'), 'Units', -4157)
    # Excel finds the fields by name only before it groups them.
    $c = $wb.SlicerCaches.Add2($pt, 'Date', 'TL_Grouped', 2); [void]$c.Slicers.Add($t, $none, 'Grouped dates', 'Date', 130, 260, 262, 108)
    [void]$pt.PivotFields('Date').DataRange.Cells(1, 1).Group($true, $true, $none, @($false, $false, $false, $false, $true, $true, $true))
    [void]$c.TimelineState.SetFilterDateRange('2023-04-01', '2024-06-30')
  }
  Step 'report filter' {
    $t = AddSheet $wb 'Page'
    $pt = $wb.PivotCaches().Create(1, 'Sales').CreatePivotTable($t.Range('A3'), 'PT_Page'); $pt.PivotFields('Region').Orientation = 3; $pt.PivotFields('Rep').Orientation = 1; [void]$pt.AddDataField($pt.PivotFields('Qty'), 'Units', -4157)
    $c = $wb.SlicerCaches.Add2($pt, 'Region'); [void]$c.Slicers.Add($t, $none, 'Region 2', 'Region', 10, 200, 144, 190); $c.SlicerItems('West').Selected = $false; $c.SlicerItems('East').Selected = $false
    $c = $wb.SlicerCaches.Add2($pt, 'Online'); [void]$c.Slicers.Add($t, $none, 'Online', 'Online', 10, 360, 144, 100); $c.CrossFilterType = 4
  }
  Step 'in a group' { $g = $wb.Worksheets.Item('Page'); $b = $g.Shapes.AddShape(1, 360, 130, 144, 30); $b.Name = 'Box'; $g.Shapes.Range(@('Online', 'Box')).Group().Name = 'Both' }
  Step 'without a PivotTable' { $t = AddSheet $wb 'Alone'; $pt = $wb.PivotCaches().Create(1, 'Sales').CreatePivotTable($t.Range('A3'), 'PT_Alone'); $c = $wb.SlicerCaches.Add2($pt, 'Product'); [void]$c.Slicers.Add($t, $none, 'Product', 'Product', 10, 260, 144, 190); $c.PivotTables.RemovePivotTable($pt) }
  Step 'own style' { $st = $wb.TableStyles.Add('My slicers'); $st.ShowAsAvailableSlicerStyle = $true; $st.TableStyleElements(1).Interior.Color = 0x99CCFF; $st.TableStyleElements(28).Interior.Color = 0x3366CC; $wb.SlicerCaches.Item(1).Slicers.Item(1).Style = 'My slicers' }
  Save $wb 'slicers.xlsx'

  # ---- windows ----
  $wb = $xl.Workbooks.Add()
  $a = $wb.Worksheets.Item(1); $a.Name = 'Split'
  $b = AddSheet $wb 'Frozen'; $c = AddSheet $wb 'Across'; $e = AddSheet $wb 'Down'
  foreach ($s in $a, $b, $c, $e) { $s.Range('A1:Z200').Formula = '=ROW()*COLUMN()' }
  $w = $wb.Windows.Item(1)
  Step 'split' { $a.Activate(); $w.SplitColumn = 3; $w.SplitRow = 8; $w.Panes.Item(4).ScrollRow = 40; $w.Panes.Item(4).ScrollColumn = 9; $w.Panes.Item(1).ScrollRow = 5 }
  Step 'frozen' { $b.Activate(); $w.SplitColumn = 1; $w.SplitRow = 2; $w.FreezePanes = $true }
  Step 'across' { $c.Activate(); $w.SplitRow = 0; $w.SplitColumn = 4 }
  Step 'down' { $e.Activate(); $w.SplitColumn = 0; $w.SplitRow = 6 }
  Step 'custom views' {
    $a.Activate(); [void]$wb.CustomViews.Add('Everything', $true, $true)
    $b.Rows.Item('5:9').Hidden = $true; $b.Range('A10:Z200').AutoFilter(1, '>100') | Out-Null; $w.Zoom = 80; $b.PageSetup.Orientation = 2; $b.PageSetup.PrintArea = 'A1:F30'
    $b.Activate(); [void]$wb.CustomViews.Add('Part of it', $true, $true)
    [void]$wb.CustomViews.Add('Only the place', $false, $false)
  }
  Step 'second window' { $w2 = $w.NewWindow(); $w2.Activate(); $b.Activate(); $w2.Zoom = 150; $w2.DisplayGridlines = $false; $w.Activate(); $a.Activate() }
  Save $wb 'windows.xlsx'

  # ---- formats ----
  $wb = $xl.Workbooks.Add()
  $s = $wb.Worksheets.Item(1); $s.Name = 'Formats'
  $r = 1
  foreach ($f in 'm/d/yyyy', '[$-F800]dddd, mmmm dd, yyyy', '[$-F400]h:mm:ss AM/PM', '[$-407]d. mmmm yyyy', '[$-40C]dddd d mmmm yyyy', '[$-C0A]ddd d mmm yyyy', '[$-411]yyyy"nen"m"gatsu"', '[$-809]dd mmmm yyyy', '[$-410]mmmm mmm mmmmm', '[$-416]dddd, d "de" mmmm', '[$-413]dddd d mmmm', '[$-41D]dddd d mmmm', '[$-406]dddd d mmmm', '[$-414]dddd d mmmm', '[$-40B]dddd d mmmm', '[$-415]dddd d mmmm', '[$-419]dddd d mmmm', '[$-804]dddd m mmmm', '[$-41F]dddd d mmmm', '[$-405]dddd d mmmm', '[$-40E]dddd d mmmm', '[$-408]dddd d mmmm', '[$-412]dddd m mmmm') {
    $s.Cells.Item($r, 1).Value2 = $f; $k = $r
    Step $f { for ($m = 0; $m -lt 12; $m++) { $x = $s.Cells.Item($k, 2 + $m); $x.NumberFormat = $f; $x.Value2 = 45294.55 + $m * 31; $s.Cells.Item($k + 40, 2 + $m).NumberFormat = '@' }; $s.Range('B:M').ColumnWidth = 60; for ($m = 0; $m -lt 12; $m++) { $s.Cells.Item($k + 40, 2 + $m).Value2 = $s.Cells.Item($k, 2 + $m).Text } }
    $r++
  }
  foreach ($f in '#,##0.00 [$€-407]', '[$€-2] #,##0.00', '[$£-809]#,##0.00', '#,##0.00\ [$€-40C]', '[$¥-411]#,##0', '$#,##0.00', '_($* #,##0.00_)') { $s.Cells.Item($r, 1).Value2 = $f; $k = $r; Step $f { $x = $s.Cells.Item($k, 2); $x.NumberFormat = $f; $x.Value2 = 1234567.891; $s.Cells.Item($k + 40, 2).NumberFormat = '@'; $s.Cells.Item($k + 40, 2).Value2 = $x.Text }; $r++ }
  Save $wb 'formats.xlsx'
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
