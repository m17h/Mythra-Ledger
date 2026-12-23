# Creates a workbook of varied charts with the installed Microsoft Excel (trendlines, error bars,
# labels, axes, 3-D, the 2016 types, a PivotChart, a chart sheet), to test reading, editing and
# saving them. Windows only. Own hidden instance.
#   powershell -NoProfile -File scripts/excel/make-charts.ps1 out.xlsx
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out)
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
function Step($name, [scriptblock]$do) { try { & $do; "ok   $name" } catch { "FAIL $name : $($_.Exception.Message)" } }
function Fill($sheet, $at, $rows) {
  $h = $rows.Count; $w = $rows[0].Count; $g = New-Object "object[,]" $h, $w
  for ($r = 0; $r -lt $h; $r++) { for ($c = 0; $c -lt $w; $c++) { $g[$r, $c] = $rows[$r][$c] } }
  $sheet.Range($at).Resize($h, $w).Value2 = $g
}
$n = 0
function Chart($type, $range, $title, $style = -1) {
  $x = 10 + ($script:n % 4) * 370; $y = 10 + [Math]::Floor($script:n / 4) * 230; $script:n++
  [void]$script:c.Activate()
  if ($range) { [void]$range.Select() }
  $ch = $script:c.Shapes.AddChart2($style, $type, $x, $y, 360, 220).Chart
  if ($range) { [void]$ch.SetSourceData($range) }
  $ch.HasTitle = $true; $ch.ChartTitle.Text = $title
  $ch
}
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Add()
  $c = $wb.Worksheets.Item(1); $c.Name = 'Charts'
  Fill $c 'AA1' @(@('Month','North','South','Share'), @('January',30,22,0.3), @('February',42,30,0.5), @('March',35,-12,0.4), @('April',58,41,0.7), @('May',64,38,0.65), @('June',49,52,0.8))
  $c.Range('AD2:AD7').NumberFormat = '0%'
  Fill $c 'AF1' @(@('Year','Quarter','Sales'), @('2023','Q1',12), @($null,'Q2',18), @($null,'Q3',9), @('2024','Q1',22), @($null,'Q2',15), @($null,'Q3',28))
  Fill $c 'AJ1' @(@('Day','Value','Size'), @(45292,3,5), @(45296,8,9), @(45310,5,3), @(45327,11,7), @(45340,9,12))
  $c.Range('AJ2:AJ6').NumberFormat = 'yyyy-mm-dd'
  Fill $c 'AN1' @(@('Group','Score'), @('A',12), @('A',15), @('A',19), @('A',14), @('A',40), @('B',22), @('B',25), @('B',21), @('B',30), @('B',27))
  Fill $c 'AQ1' @(@('Date','Open','High','Low','Close'), @(45292,100,106,95,102), @(45293,102,110,100,98), @(45294,98,104,96,103), @(45295,103,112,101,110))
  $c.Range('AQ2:AQ5').NumberFormat = 'yyyy-mm-dd'
  $c.Range('AS10').Value2 = 'Title from a cell'
  $m = $c.Range('AA1:AC7')
  Step 'columns, trendline, error bars, labels' {
    $ch = Chart 51 $m 'Columns'
    $t = $ch.SeriesCollection(1).Trendlines().Add(3, 2); $t.Forward2 = 1; $t.DisplayEquation = $true; $t.DisplayRSquared = $true
    [void]$ch.SeriesCollection(2).ErrorBar(1, 1, 2, 10)
    $ch.SeriesCollection(1).HasDataLabels = $true; $ch.SeriesCollection(1).DataLabels().NumberFormat = '0.0'
    $ch.SeriesCollection(1).Points(3).Format.Fill.ForeColor.RGB = 255
    $ch.ChartGroups(1).GapWidth = 80; $ch.ChartGroups(1).Overlap = 20
  }
  Step 'axes: log, reverse, units, minor' {
    $ch = Chart 4 $c.Range('AA1:AB7') 'Axes'
    $a = $ch.Axes(2); $a.MinimumScale = 10; $a.MaximumScale = 80; $a.MajorUnit = 20; $a.MinorUnit = 5; $a.HasMinorGridlines = $true; $a.MajorTickMark = 3; $a.TickLabels.NumberFormat = '#,##0.0'; $a.HasTitle = $true; $a.AxisTitle.Text = 'Units'
    $b = $ch.Axes(1); $b.ReversePlotOrder = $true; $b.TickLabels.Orientation = 45; $b.TickLabelSpacing = 2
    $ch.SeriesCollection(1).Smooth = $true; $ch.SeriesCollection(1).MarkerStyle = 2; $ch.SeriesCollection(1).MarkerSize = 9
  }
  Step 'combo with secondary axis' { $ch = Chart 51 $c.Range('AA1:AD7') 'Combo'; $s = $ch.SeriesCollection(3); $s.ChartType = 65; $s.AxisGroup = 2; $ch.Axes(2, 2).HasTitle = $true; $ch.Axes(2, 2).AxisTitle.Text = 'Share' }
  Step 'line with drop, high-low, up/down, table' { $ch = Chart 65 $m 'Lines'; $g = $ch.ChartGroups(1); $g.HasDropLines = $true; $g.HasHiLoLines = $true; $g.HasUpDownBars = $true; $ch.HasDataTable = $true }
  Step 'multi-level categories' { [void](Chart 51 $c.Range('AF1:AH7') 'Levels') }
  Step 'date axis' { $ch = Chart 51 $c.Range('AJ1:AK6') 'Dates'; $ch.Axes(1).BaseUnit = 0; $ch.Axes(1).MajorUnitScale = 0; $ch.Axes(1).MajorUnit = 14 }
  Step 'scatter' { $ch = Chart 72 $c.Range('AK1:AL6') 'Scatter'; $ch.Axes(1).ScaleType = -4133; [void]$ch.SeriesCollection(1).Trendlines().Add(-4132); [void]$ch.SeriesCollection(1).ErrorBar(1, 1, 1, 1) }
  Step 'bubble' { $ch = Chart 15 $c.Range('AJ2:AL6') 'Bubble'; $ch.ChartGroups(1).BubbleScale = 60 }
  Step 'pie' { $ch = Chart 5 $c.Range('AA1:AB7') 'Pie'; $s = $ch.SeriesCollection(1); $s.HasDataLabels = $true; $l = $s.DataLabels(); $l.ShowPercentage = $true; $l.ShowValue = $false; $l.ShowCategoryName = $true; $l.Position = 2; $s.Points(2).Explosion = 20; $ch.ChartGroups(1).FirstSliceAngle = 60 }
  Step 'doughnut' { $ch = Chart -4120 $m 'Doughnut'; $ch.ChartGroups(1).DoughnutHoleSize = 65 }
  Step 'pie of pie' { $ch = Chart 68 $c.Range('AA1:AB7') 'Pie of pie'; $ch.ChartGroups(1).SplitType = 1; $ch.ChartGroups(1).SplitValue = 3 }
  Step 'radar' { [void](Chart 82 $m 'Filled radar') }
  Step 'stock' { [void](Chart 89 $c.Range('AQ1:AU5') 'Stock') }
  Step 'area, title from a cell' { $ch = Chart 76 $c.Range('AF1:AH7') 'Area'; $ch.ChartTitle.Formula = '=Charts!R10C45' }
  Step 'gradient, shadow, chart styles' { $ch = Chart 57 $m 'Fancy bars'; $ch.SeriesCollection(1).Format.Fill.TwoColorGradient(1, 1); $ch.SeriesCollection(2).Format.Shadow.Visible = -1; $ch.ChartArea.Format.Fill.ForeColor.ObjectThemeColor = 5; $ch.ChartArea.RoundedCorners = $true }
  Step '3-D columns' { $ch = Chart -4100 $m '3-D'; $ch.Rotation = 30; $ch.Elevation = 20 }
  Step 'surface' { [void](Chart 83 $m 'Surface') }
  Step 'histogram' { [void](Chart 118 $c.Range('AO1:AO11') 'Histogram') }
  Step 'pareto' { [void](Chart 122 $c.Range('AA1:AB7') 'Pareto') }
  Step 'box' { [void](Chart 121 $c.Range('AN1:AO11') 'Box') }
  Step 'waterfall' { $ch = Chart 119 $c.Range('AA1:AB7') 'Waterfall'; $ch.FullSeriesCollection(1).Points(6).IsTotal = $true }
  Step 'treemap' { [void](Chart 117 $c.Range('AF1:AH7') 'Treemap') }
  Step 'sunburst' { [void](Chart 120 $c.Range('AF1:AH7') 'Sunburst') }
  Step 'funnel' { [void](Chart 123 $c.Range('AA1:AB7') 'Funnel') }
  Step 'pivot chart' {
    $d = $wb.Worksheets.Add([Type]::Missing, $c); $d.Name = 'Data'
    Fill $d 'A1' @(@('Region','Product','Qty'), @('North','Apple',5), @('South','Pear',7), @('North','Pear',3), @('West','Apple',9), @('South','Fig',4), @('West','Fig',6))
    $p = $wb.Worksheets.Add([Type]::Missing, $d); $p.Name = 'Pivot'
    $pt = $wb.PivotCaches().Create(1, 'Data!R1C1:R7C3').CreatePivotTable($p.Range('A3'), 'PT1')
    $pt.PivotFields('Region').Orientation = 1; $pt.PivotFields('Product').Orientation = 2
    [void]$pt.AddDataField($pt.PivotFields('Qty'), 'Total qty', -4157)
    $ch = $p.Shapes.AddChart2(201, 51, 350, 20, 360, 220).Chart; $ch.SetSourceData($pt.TableRange1); $ch.HasTitle = $true; $ch.ChartTitle.Text = 'Pivot chart'
  }
  Step 'chart sheet' {
    $s = $wb.Charts.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count)); $s.Name = 'Big chart'; $s.ChartType = 51; $s.SetSourceData($m); $s.HasTitle = $true; $s.ChartTitle.Text = 'On its own sheet'; $s.Tab.Color = 255
  }
  Step 'save' { $c.Activate(); $wb.SaveAs($path, 51) }
  $wb.Close($false)
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
