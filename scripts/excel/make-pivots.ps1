# Creates a workbook full of PivotTables with the installed Microsoft Excel: one sheet per case, all on
# one source, to test reading, recomputing and saving them against what Excel really does. Windows only,
# own hidden instance.
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel/make-pivots.ps1 out.xlsx
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out)
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$none = [Type]::Missing
$ROW = 1; $COL = 2; $PAGE = 3; $SUM = -4157; $COUNT = -4112; $AVG = -4106; $MAX = -4136
function Step($label, [scriptblock]$body) { try { & $body; "ok   $label" } catch { "FAIL $label : $($_.Exception.Message)" } }
# A PivotTable on a sheet of its own; $do gets it as $pt.
function Pivot($name, [scriptblock]$do, $cache = $null, $at = 'A3', $src = 'Sales') {
  Step $name {
    $script:s = $wb.Worksheets.Add($none, $wb.Worksheets.Item($wb.Worksheets.Count)); $script:s.Name = $name
    if (-not $cache) { $cache = $wb.PivotCaches().Create(1, $src) }
    $script:pt = $cache.CreatePivotTable($script:s.Range($at), "PT_$name")
    $pt = $script:pt
    . $do
  }
}
function Field($f, $where) { $pt.PivotFields($f).Orientation = $where }
function Val($f, $caption, $fn = $SUM) { $pt.AddDataField($pt.PivotFields($f), $caption, $fn) }
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Add()
  $d = $wb.Worksheets.Item(1); $d.Name = 'Data'
  $regions = 'North', 'South', 'West', 'East'; $reps = 'Ann', 'Bob', 'Cid', 'Dee', 'Eve'; $products = 'Apple', 'Pear', 'Fig', 'Kiwi'
  $n = 80
  $grid = New-Object 'object[,]' ($n + 1), 8
  $head = 'Date', 'Region', 'Rep', 'Product', 'Qty', 'Price', 'Revenue', 'Online'
  for ($c = 0; $c -lt 8; $c++) { $grid[0, $c] = $head[$c] }
  for ($i = 1; $i -le $n; $i++) {
    $q = 1 + ($i * 7) % 23; $p = 1.25 + (($i * 5) % 9) * 0.5
    $grid[$i, 0] = 44936 + ($i * 37) % 700; $grid[$i, 1] = $regions[($i * 3 + [math]::Floor($i / 7)) % 4]; $grid[$i, 2] = $reps[($i * 2 + [math]::Floor($i / 5)) % 5]
    $grid[$i, 3] = $products[($i * 3 + [math]::Floor($i / 4)) % 4]; $grid[$i, 4] = $q; $grid[$i, 5] = $p; $grid[$i, 6] = $q * $p; $grid[$i, 7] = ($i % 3 -eq 0)
  }
  $grid[13, 1] = $null; $grid[29, 4] = $null
  $d.Range("A1:H$($n + 1)").Value2 = $grid
  $d.Range("A2:A$($n + 1)").NumberFormat = 'yyyy-mm-dd'
  $lo = $d.ListObjects.Add(1, $d.Range("A1:H$($n + 1)"), $null, 1); $lo.Name = 'Sales'
  $d.Range("J1:K6").Value2 = $d.Range("B1:C6").Value2; $d.Range('K1').Value2 = 'Who'; $d.Range('L1').Value2 = 'N'
  for ($i = 2; $i -le 6; $i++) { $d.Range("L$i").Value2 = $i * 10 }
  [void]$wb.Names.Add('Small', "=Data!`$J`$1:`$L`$6")
  $shared = $wb.PivotCaches().Create(1, 'Sales')

  Pivot 'Compact' { Field Region $ROW; Field Product $ROW; [void](Val Revenue 'Sum of Revenue') } $shared
  Pivot 'Cross' { Field Region $ROW; Field Product $COL; [void](Val Revenue 'Sum of Revenue'); [void](Val Qty 'Units' $AVG); $pt.PivotFields('Units').NumberFormat = '0.00' } $shared
  Pivot 'Cross2' { Field Region $ROW; Field Product $COL; Field Online $COL; [void](Val Revenue 'Total') } $shared
  Pivot 'ValuesOnRows' { Field Region $ROW; [void](Val Revenue 'Rev'); [void](Val Qty 'Units'); $pt.DataPivotField.Orientation = $ROW } $shared
  Pivot 'ValuesOuter' { Field Region $ROW; Field Product $COL; [void](Val Revenue 'Rev'); [void](Val Qty 'Units'); $pt.DataPivotField.Orientation = $ROW; $pt.DataPivotField.Position = 1 } $shared
  Pivot 'Tabular' { Field Region $ROW; Field Product $ROW; Field Rep $COL; [void](Val Qty 'Units'); $pt.RowAxisLayout(1); $pt.RepeatAllLabels(2); $pt.PivotFields('Region').LayoutBlankLine = $true; $pt.TableStyle2 = 'PivotStyleMedium9'; $pt.ShowTableStyleRowStripes = $true } $shared
  Pivot 'Tabular3' { Field Region $ROW; Field Product $ROW; Field Online $ROW; [void](Val Qty 'Units'); $pt.RowAxisLayout(1) } $shared
  Pivot 'Outline' { Field Region $ROW; Field Product $ROW; [void](Val Qty 'Units'); [void](Val Revenue 'Rev'); $pt.RowAxisLayout(2) } $shared
  Pivot 'OutlineBottom' { Field Region $ROW; Field Product $ROW; [void](Val Qty 'Units'); $pt.RowAxisLayout(2); $pt.SubtotalLocation(2) } $shared
  Pivot 'CompactBottom' { Field Region $ROW; Field Product $ROW; [void](Val Qty 'Units'); $pt.SubtotalLocation(2); $pt.PivotFields('Region').LayoutBlankLine = $true } $shared
  Pivot 'NoRowTotals' { Field Region $ROW; Field Rep $COL; [void](Val Qty 'Units'); $pt.RowGrand = $false } $shared
  Pivot 'NoColTotals' { Field Region $ROW; Field Rep $COL; [void](Val Qty 'Units'); $pt.ColumnGrand = $false } $shared
  Pivot 'NoTotals' { Field Region $ROW; Field Product $ROW; Field Rep $COL; Field Online $COL; [void](Val Qty 'Units'); $pt.RowGrand = $false; $pt.ColumnGrand = $false; $pt.PivotFields('Region').Subtotals(1) = $false; $pt.PivotFields('Rep').Subtotals(1) = $false } $shared
  Pivot 'CustomSubtotals' { Field Region $ROW; Field Product $ROW; [void](Val Qty 'Units'); $pt.PivotFields('Region').Subtotals = @($false, $true, $true, $true, $false, $false, $false, $false, $false, $false, $false, $false) } $shared
  Pivot 'Filters' { Field Region $PAGE; Field Product $PAGE; Field Rep $ROW; [void](Val Qty 'Units'); $pt.PivotFields('Region').CurrentPage = 'North'; $pt.PivotFields('Product').EnableMultiplePageItems = $true; $pt.PivotFields('Product').PivotItems('Fig').Visible = $false } $shared 'A5'
  Pivot 'Hidden' { Field Region $ROW; Field Product $ROW; [void](Val Qty 'Units'); $pt.PivotFields('Region').PivotItems('West').Visible = $false; $pt.PivotFields('Region').PivotItems('North').ShowDetail = $false } $shared
  Pivot 'LabelFilter' { Field Rep $ROW; [void](Val Qty 'Units'); [void]$pt.PivotFields('Rep').PivotFilters().Add2(21, $none, 'B') } $shared
  Pivot 'ValueFilter' { Field Rep $ROW; Field Region $ROW; [void](Val Qty 'Units'); $v = $pt.DataFields(1); [void]$pt.PivotFields('Rep').PivotFilters().Add2(9, $v, 180) } $shared
  Pivot 'Top10' { Field Rep $ROW; Field Region $ROW; [void](Val Qty 'Units'); $v = $pt.DataFields(1); [void]$pt.PivotFields('Rep').PivotFilters().Add2(1, $v, 2) } $shared
  Pivot 'SortValue' { Field Product $ROW; [void](Val Qty 'Units'); $pt.PivotFields('Product').AutoSort(2, 'Units') } $shared
  Pivot 'Manual' { Field Product $ROW; [void](Val Qty 'Units'); $pt.PivotFields('Product').AutoSort(-4135, 'Product'); $pt.PivotFields('Product').PivotItems('Kiwi').Position = 1 } $shared
  Pivot 'Captions' { Field Product $ROW; [void](Val Qty 'Units'); $pt.PivotFields('Product').PivotItems('Kiwi').Caption = 'Kiwi fruit'; $pt.CompactLayoutRowHeader = 'What'; $pt.GrandTotalName = 'All of it'; $pt.PivotFields('Product').Caption = 'Goods' } $shared
  Pivot 'ShowAs' {
    Field Region $ROW; Field Product $COL
    $k = 0
    foreach ($m in @(@(-4143, '', ''), @(8, '', ''), @(7, '', ''), @(6, '', ''), @(9, '', ''))) { $k++; $v = Val Qty "v$k"; $v.Calculation = $m[0] }
  } $shared
  Pivot 'ShowAsBase' {
    Field Rep $ROW; Field Region $ROW
    $k = 0
    foreach ($m in @(@(2, 'Rep', 'Bob'), @(3, 'Rep', 'Bob'), @(4, 'Rep', 'Bob'), @(5, 'Rep', ''), @(13, 'Rep', ''), @(14, 'Rep', ''), @(15, 'Rep', ''), @(10, '', ''), @(12, 'Rep', ''), @(2, 'Rep', '(previous)'), @(4, 'Region', '(next)'))) { $k++; $v = Val Qty "b$k"; $v.Calculation = $m[0]; if ($m[1]) { $v.BaseField = $m[1] }; if ($m[2]) { $v.BaseItem = $m[2] } }
  } $shared
  Pivot 'ShowAsCol' { Field Rep $ROW; Field Region $COL; $v = Val Qty 'c1'; $v.Calculation = 5; $v.BaseField = 'Region'; $v = Val Qty 'c2'; $v.Calculation = 11; $v = Val Qty 'c3'; $v.Calculation = 4; $v.BaseField = 'Region'; $v.BaseItem = '(previous)' } $shared
  Pivot 'Functions' { Field Region $ROW; $k = 0; foreach ($fn in $COUNT, $AVG, $MAX, -4139, -4149, 9999, -4155, -4156, -4164, -4165) { $k++; try { [void](Val Qty "f$k" $fn) } catch {} } } $shared
  Pivot 'Empty' { Field Rep $ROW; Field Product $COL; Field Online $COL; [void](Val Qty 'Units'); $pt.PivotFields('Region').Orientation = $PAGE; $pt.PivotFields('Region').CurrentPage = 'East'; $pt.NullString = 'none'; $pt.DisplayErrorString = $true; $pt.ErrorString = 'oops'; $pt.PivotFields('Product').ShowAllItems = $true; $pt.PivotFields('Online').ShowAllItems = $true } $shared 'A4'
  Pivot 'VRowsCompact' { Field Region $ROW; Field Online $ROW; [void](Val Revenue 'Rev'); [void](Val Qty 'Units'); $pt.DataPivotField.Orientation = $ROW; $pt.RowAxisLayout(0) } $shared
  Pivot 'VRowsOutline' { Field Region $ROW; Field Online $ROW; [void](Val Revenue 'Rev'); [void](Val Qty 'Units'); $pt.DataPivotField.Orientation = $ROW; $pt.RowAxisLayout(2) } $shared
  Pivot 'VRowsTabular' { Field Region $ROW; Field Online $ROW; [void](Val Revenue 'Rev'); [void](Val Qty 'Units'); $pt.DataPivotField.Orientation = $ROW; $pt.RowAxisLayout(1) } $shared
  Pivot 'VRowsMiddle' { Field Region $ROW; Field Online $ROW; [void](Val Revenue 'Rev'); [void](Val Qty 'Units'); $pt.DataPivotField.Orientation = $ROW; $pt.DataPivotField.Position = 2; $pt.RowAxisLayout(0) } $shared
  Pivot 'VRowsMidTab' { Field Region $ROW; Field Online $ROW; [void](Val Revenue 'Rev'); [void](Val Qty 'Units'); $pt.DataPivotField.Orientation = $ROW; $pt.DataPivotField.Position = 2; $pt.RowAxisLayout(1) } $shared
  Pivot 'VRowsFirst' { Field Region $ROW; Field Online $ROW; [void](Val Revenue 'Rev'); [void](Val Qty 'Units'); $pt.DataPivotField.Orientation = $ROW; $pt.DataPivotField.Position = 1; $pt.RowAxisLayout(0) } $shared
  Pivot 'VRowsOnly' { [void](Val Revenue 'Rev'); [void](Val Qty 'Units'); $pt.DataPivotField.Orientation = $ROW } $shared
  Pivot 'VColsOuter' { Field Region $ROW; Field Product $COL; Field Online $COL; [void](Val Revenue 'Rev'); [void](Val Qty 'Units'); $pt.DataPivotField.Position = 1 } $shared
  Pivot 'VColsMiddle' { Field Region $ROW; Field Product $COL; Field Online $COL; [void](Val Revenue 'Rev'); [void](Val Qty 'Units'); $pt.DataPivotField.Position = 2 } $shared
  Pivot 'CustomCols' { Field Region $ROW; Field Product $COL; Field Online $COL; [void](Val Qty 'Units'); $pt.PivotFields('Product').Subtotals = @($false, $true, $true, $false, $false, $false, $false, $false, $false, $false, $false, $false) } $shared
  Pivot 'CustomTab' { Field Region $ROW; Field Online $ROW; [void](Val Qty 'Units'); [void](Val Revenue 'Rev' $AVG); $pt.RowAxisLayout(1); $pt.PivotFields('Region').Subtotals = @($false, $true, $true, $false, $false, $false, $false, $false, $false, $false, $false, $false) } $shared
  Pivot 'Mixed' { Field Region $ROW; Field Online $ROW; Field Product $ROW; [void](Val Qty 'Units'); $pt.RowAxisLayout(0); $pt.PivotFields('Region').LayoutForm = 0; $pt.PivotFields('Region').LayoutCompactRow = $false } $shared
  Pivot 'Mixed2' { Field Region $ROW; Field Online $ROW; Field Product $ROW; [void](Val Qty 'Units'); $pt.RowAxisLayout(0); $pt.PivotFields('Online').LayoutForm = 0 } $shared
  Pivot 'Collapsed' { Field Region $ROW; Field Online $ROW; Field Product $ROW; Field Rep $COL; Field Date $COL; $pt.PivotFields('Date').Orientation = 0; [void](Val Qty 'Units'); $pt.RowAxisLayout(1); $pt.PivotFields('Online').ShowDetail = $false } $shared
  Pivot 'CollapsedCols' { Field Region $ROW; Field Product $COL; Field Online $COL; [void](Val Qty 'Units'); [void](Val Revenue 'Rev'); $pt.PivotFields('Product').PivotItems('Fig').ShowDetail = $false } $shared
  Pivot 'NoData' { Field Region $ROW; Field Product $ROW; [void](Val Qty 'Units'); $pt.PivotFields('Product').ShowAllItems = $true } $shared
  Pivot 'BlankTab' { Field Region $ROW; Field Online $ROW; [void](Val Qty 'Units'); $pt.RowAxisLayout(1); $pt.PivotFields('Region').LayoutBlankLine = $true; $pt.PivotFields('Region').Subtotals(1) = $false } $shared
  Pivot 'RepeatOutline' { Field Region $ROW; Field Online $ROW; Field Product $ROW; [void](Val Qty 'Units'); $pt.RowAxisLayout(2); $pt.RepeatAllLabels(2) } $shared
  Pivot 'Pages' { Field Region $PAGE; Field Product $PAGE; Field Online $PAGE; Field Rep $ROW; [void](Val Qty 'Units'); $pt.PageFieldWrapCount = 2 } $shared 'A5'
  Pivot 'PagesOver' { Field Region $PAGE; Field Product $PAGE; Field Online $PAGE; Field Rep $ROW; [void](Val Qty 'Units'); $pt.PageFieldWrapCount = 2; $pt.PageFieldOrder = 2 } $shared 'A5'
  Pivot 'ShowAsEdge' {
    Field Region $ROW; Field Product $COL
    $k = 0
    foreach ($m in @(@(2, 'Product', 'Apple'), @(3, 'Product', 'Apple'), @(4, 'Product', 'Apple'), @(5, 'Product', ''), @(13, 'Product', ''), @(14, 'Product', ''), @(15, 'Product', ''), @(12, 'Product', ''), @(2, 'Region', '(previous)'), @(3, 'Region', '(next)'))) { $k++; $v = Val Qty "e$k"; $v.Calculation = $m[0]; if ($m[1]) { $v.BaseField = $m[1] }; if ($m[2]) { $v.BaseItem = $m[2] } }
  } $shared
  Pivot 'ShowAsDeep' {
    Field Region $ROW; Field Online $ROW; Field Product $COL; Field Rep $COL
    $k = 0
    foreach ($m in @(@(10, '', ''), @(11, '', ''), @(12, 'Region', ''), @(12, 'Online', ''), @(12, 'Product', ''))) { $k++; $v = Val Qty "d$k"; $v.Calculation = $m[0]; if ($m[1]) { $v.BaseField = $m[1] } }
  } $shared
  Pivot 'TopSum' { Field Rep $ROW; Field Region $ROW; [void](Val Qty 'Units'); $v = $pt.DataFields(1); [void]$pt.PivotFields('Rep').PivotFilters().Add2(5, $v, 500); [void]$pt.PivotFields('Region').PivotFilters().Add2(3, $v, 60) } $shared
  Pivot 'BottomCount' { Field Region $ROW; Field Rep $COL; [void](Val Qty 'Units'); $v = $pt.DataFields(1); [void]$pt.PivotFields('Region').PivotFilters().Add2(2, $v, 2); [void]$pt.PivotFields('Rep').PivotFilters().Add2(13, $v, 40, 80) } $shared
  Pivot 'LabelBetween' { Field Rep $ROW; Field Qty $COL; [void](Val Revenue 'Rev'); [void]$pt.PivotFields('Rep').PivotFilters().Add2(27, $none, 'B', 'Dee'); [void]$pt.PivotFields('Qty').PivotFilters().Add2(23, $none, '15') } $shared
  Pivot 'DateFilter' { Field Date $ROW; [void](Val Qty 'Units'); [void]$pt.PivotFields('Date').PivotFilters().Add2(35, $none, '2023-02-01', '2023-05-15') } $shared
  Pivot 'Dates' { Field Date $ROW; [void](Val Qty 'Units') } $shared

  # Grouping changes the cache, so each of these has its own.
  $xlDatabase = 1
  function Own { $c = $wb.PivotCaches().Create($xlDatabase, 'Sales'); return $c }
  Pivot 'DateGroups' { Field Date $ROW; [void](Val Qty 'Units'); [void]$pt.PivotFields('Date').DataRange.Cells(1, 1).Group($true, $true, $none, @($false, $false, $false, $false, $true, $true, $true)) } (Own)
  Pivot 'DateDays' { Field Date $ROW; [void](Val Qty 'Units'); [void]$pt.PivotFields('Date').DataRange.Cells(1, 1).Group($true, $true, 30, @($false, $false, $false, $true, $false, $false, $false)) } (Own)
  Pivot 'NumberGroups' { Field Qty $ROW; [void](Val Revenue 'Rev'); [void]$pt.PivotFields('Qty').DataRange.Cells(1, 1).Group(0, 20, 5) } (Own)
  Pivot 'ManualGroups' {
    Field Product $ROW; [void](Val Qty 'Units')
    $r = $pt.PivotFields('Product').DataRange
    [void]$s.Range('A4:A5').Group()
    $pt.PivotFields('Product2').PivotItems('Group1').Caption = 'Best'
  } (Own)
  Pivot 'CalcField' { Field Region $ROW; [void]$pt.CalculatedFields().Add('Tax', '=Revenue* 0.2', $true); [void]$pt.CalculatedFields().Add('Avg price', "=IF(Qty>150,Revenue/Qty,Tax-1)", $true); [void](Val Revenue 'Rev'); [void](Val Tax 'Sum of Tax'); [void](Val 'Avg price' 'Avg') } (Own)
  # Empty intersections: Excel works a calculated field out with zeros there. (With Date on rows instead of Rep, Excel
  # shows #DIV/0! in the corner total though its parts are fine; the app shows the quotient, so that one is not here.)
  Pivot 'CalcCross' { Field Rep $ROW; Field Product $COL; Field Online $COL; [void]$pt.CalculatedFields().Add('Each', '=Revenue/Qty', $true); [void]$pt.CalculatedFields().Add('Plus', '=Qty+2', $true); [void](Val Qty 'Units'); [void](Val Each 'Per'); [void](Val Plus 'Two') } (Own)
  Pivot 'CalcItem' { Field Product $ROW; Field Region $COL; [void]$pt.PivotFields('Product').CalculatedItems().Add('Pome', "=Apple+Pear*2", $true); [void]$pt.PivotFields('Region').CalculatedItems().Add('NS', '=North-South', $true); [void](Val Qty 'Units') } (Own)
  Pivot 'PriceGroups' { Field Price $ROW; [void](Val Qty 'Units'); [void]$pt.PivotFields('Price').DataRange.Cells(1, 1).Group($true, $true, 1) } (Own)
  Pivot 'PriceGroups2' { Field Price $ROW; [void](Val Qty 'Units'); [void]$pt.PivotFields('Price').DataRange.Cells(1, 1).Group(1.5, 4, 0.5) } (Own)
  Pivot 'QtyAuto' { Field Qty $ROW; [void](Val Revenue 'Rev'); [void]$pt.PivotFields('Qty').DataRange.Cells(1, 1).Group($true, $true, 10) } (Own)
  Pivot 'TimeGroups' { Field Date $ROW; [void](Val Qty 'Units'); [void]$pt.PivotFields('Date').DataRange.Cells(1, 1).Group($true, $true, $none, @($true, $true, $true, $true, $true, $false, $false)) } (Own)
  Pivot 'DateSpan' { Field Date $ROW; [void](Val Qty 'Units'); [void]$pt.PivotFields('Date').DataRange.Cells(1, 1).Group([datetime]'2023-03-10', [datetime]'2024-02-20', $none, @($false, $false, $false, $false, $true, $false, $true)) } (Own)
  Pivot 'GroupTwice' { Field Rep $ROW; Field Region $ROW; [void](Val Qty 'Units'); $pt.PivotFields('Rep').ShowDetail = $false; [void]$s.Range('A4:A5').Group(); $pt.PivotFields('Rep2').ShowDetail = $false; [void]$s.Range('A5:A6').Group() } (Own)
  Pivot 'CalcItemDeep' { Field Region $ROW; Field Product $ROW; Field Online $COL; [void]$pt.PivotFields('Product').CalculatedItems().Add('AF', "=Apple-Fig", $true); [void](Val Qty 'Units') } (Own)
  Pivot 'RangeSource' { Field Region $ROW; [void](Val N 'Sum of N') } $null 'B4' "Data!R1C10:R6C12"
  Pivot 'NameSource' { Field Who $ROW; [void](Val N 'Sum of N') } $null 'A3' 'Small'
  Pivot 'OnlyValues' { [void](Val Qty 'Units') } $shared
  Pivot 'OnlyValues2' { [void](Val Qty 'Units'); [void](Val Revenue 'Rev') } $shared
  Pivot 'OnlyRows' { Field Region $ROW; Field Rep $ROW } $shared
  Pivot 'ColsOnly' { Field Region $COL; [void](Val Qty 'Units') } $shared
  Pivot 'WithSlicer' {
    Field Region $ROW; Field Product $COL; [void](Val Qty 'Units')
    $sc = $wb.SlicerCaches.Add2($pt, 'Rep'); [void]$sc.Slicers.Add($s, $none, 'Rep', 'Rep', 10, 420, 120, 160)
    $sc.SlicerItems('Bob').Selected = $false
    $tc = $wb.SlicerCaches.Add2($pt, 'Date', $none, 2); [void]$tc.Slicers.Add($s, $none, 'Date', 'Date', 200, 420, 260, 110)
    [void]$tc.TimelineState.SetFilterDateRange('2023-02-01', '2023-12-31')
  } $shared
  Step 'data model' {
    $cn = $wb.Connections.Add2('WorksheetConnection_Sales', '', "WORKSHEET;$path", "Data!Sales", 7, $true, $false)
    $script:s = $wb.Worksheets.Add($none, $wb.Worksheets.Item($wb.Worksheets.Count)); $script:s.Name = 'Model'
    $pc = $wb.PivotCaches().Create(2, $cn, 8)
    $mp = $pc.CreatePivotTable($script:s.Range('A3'), 'PT_Model')
    $mp.CubeFields('[Sales].[Region]').Orientation = 1
    [void]$mp.AddDataField($mp.CubeFields.GetMeasure('[Sales].[Rep]', 11, 'Reps'))
  }
  if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Confirm:$false }
  $wb.SaveAs($path, 51)
  $wb.Close($false)
  "saved $path"
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
