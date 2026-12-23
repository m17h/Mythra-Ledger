# Creates a feature-rich workbook with the installed Microsoft Excel, to test import and saving
# against files Excel really wrote. Windows only. Own hidden instance.
#   powershell -NoProfile -File scripts/excel/make-fixture.ps1 out.xlsx
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out)
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
function Step($name, [scriptblock]$do) { try { & $do; "ok   $name" } catch { "FAIL $name : $($_.Exception.Message)" } }
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Add()
  $d = $wb.Worksheets.Item(1); $d.Name = 'Data'
  $rows = @(@('Date','Region','Product','Qty','Price'), @(45292,'North','Apple',5,1.5), @(45330,'South','Pear',7,2.25), @(45371,'North','Pear',3,2.25), @(45410,'West','Apple',9,1.5), @(45460,'South','Fig',4,4), @(45502,'West','Fig',6,4))
  $grid = New-Object "object[,]" 7, 5
  for ($r = 0; $r -lt 7; $r++) { for ($c = 0; $c -lt 5; $c++) { $grid[$r, $c] = $rows[$r][$c] } }
  $d.Range("A1:E7").Value2 = $grid
  $d.Range('A2:A7').NumberFormat = 'yyyy-mm-dd'
  Step 'table' { $lo = $d.ListObjects.Add(1, $d.Range('A1:E7'), $null, 1); $lo.Name = 'Sales'; $lo.ShowTotals = $true }
  $p = $wb.Worksheets.Add([Type]::Missing, $d); $p.Name = 'Pivot'
  Step 'pivot' {
    $pc = $wb.PivotCaches().Create(1, 'Sales')
    $script:pt = $pc.CreatePivotTable($p.Range('A3'), 'PT1')
    $script:pt.PivotFields('Region').Orientation = 1; $script:pt.PivotFields('Product').Orientation = 2
    [void]$script:pt.AddDataField($script:pt.PivotFields('Qty'), 'Total qty', -4157)
  }
  Step 'slicer' { $sc = $wb.SlicerCaches.Add2($script:pt, 'Product'); [void]$sc.Slicers.Add($p, [Type]::Missing, 'Product', 'Product', 20, 400, 140, 160) }
  $m = $wb.Worksheets.Add([Type]::Missing, $p); $m.Name = 'Mix'
  Step 'rich text' { $m.Range('A1').Value2 = 'plain red bold'; $f = $m.Range('A1').Characters(7, 3).Font; $f.Color = 255; $f.Bold = $true }
  Step 'theme colour' { $m.Range('A2').Value2 = 'theme'; $m.Range('A2').Interior.ThemeColor = 5; $m.Range('A2').Interior.TintAndShade = 0.6 }
  Step 'gradient' { $m.Range('A3').Value2 = 'gradient'; $m.Range('A3').Interior.Pattern = 4000 }
  Step 'cell style' { $m.Range('A4').Value2 = 'styled'; $m.Range('A4').Style = 'Good' }
  Step 'shape' { $s = $m.Shapes.AddShape(5, 200, 20, 120, 50); $s.TextFrame2.TextRange.Text = 'Hello shape' }
  Step 'text box' { $s = $m.Shapes.AddTextbox(1, 200, 90, 120, 40); $s.TextFrame2.TextRange.Text = 'Text box' }
  Step 'checkbox control' { [void]$m.CheckBoxes().Add(200, 140, 90, 18) }
  Step 'note' { [void]$m.Range('B1').AddComment('A note') }
  Step 'threaded comment' { $t = $m.Range('B2').AddCommentThreaded('First'); [void]$t.AddReply('Reply') }
  Step 'cond format' { $m.Range('D1:D3').Value2 = 5; [void]$m.Range('D1:D3').FormatConditions.AddDatabar() }
  Step 'validation' { [void]$m.Range('E1').Validation.Add(3, 1, 1, 'Yes,No') }
  Step 'sparkline' { [void]$m.Range('F1').SparklineGroups.Add(1, 'Data!D2:D7') }
  Step 'dynamic array' { $m.Range('H1').Formula2 = '=SEQUENCE(3)*2' }
  Step 'chart trendline' { $ch = $m.Shapes.AddChart2(201, 51, 20, 200, 300, 180).Chart; $ch.SetSourceData($d.Range('D1:D7')); [void]$ch.SeriesCollection(1).Trendlines().Add(-4132) }
  Step 'waterfall chart' { [void]$m.Shapes.AddChart2(395, 119, 340, 200, 300, 180) }
  Step 'group rows' { [void]$m.Rows('10:12').Group() }
  Step 'save' { $wb.SaveAs($path, 51) }
  $wb.Close($false)
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
