# Creates a workbook with the installed Microsoft Excel that holds every kind of filter and sort, an advanced
# filter, watches, ignored errors and iterative calculation, to test import and saving against files Excel really wrote.
# Windows only. Own hidden instance.
#   powershell -NoProfile -File scripts/excel/make-filter-fixture.ps1 out.xlsx
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out)
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$m = [Type]::Missing
function Step($name, [scriptblock]$do) { try { & $do; "ok   $name" } catch { "FAIL $name : $($_.Exception.Message)" } }
function New-Data($name) {
  $s = $wb.Worksheets.Add($m, $wb.Worksheets.Item($wb.Worksheets.Count)); $s.Name = $name
  $rows = @(@('Date','Region','Qty','Mark'), @(45292,'North',5,1), @(45330,'south',7,2), @(45371,'North',3,3), @(45702,'West',9,4), @(45460,'South',4,5), @(45502,'West',6,6))
  $grid = New-Object "object[,]" 7, 4
  for ($r = 0; $r -lt 7; $r++) { for ($c = 0; $c -lt 4; $c++) { $grid[$r, $c] = $rows[$r][$c] } }
  $s.Range('A1:D7').Value2 = $grid
  $s.Range('A2:A7').NumberFormat = 'yyyy-mm-dd'
  $s.Range('B2').Interior.Color = 255; $s.Range('B4').Interior.Color = 255; $s.Range('B3').Interior.Color = 65535
  $s.Range('C2').Font.Color = 255; $s.Range('C5').Font.Color = 255
  $i = $s.Range('D2:D7').FormatConditions.AddIconSetCondition(); $i.IconSet = $wb.IconSets.Item(1)
  return $s
}
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Add()
  Step 'cell colour' { $s = New-Data 'CellColour'; [void]$s.Range('A1:D7').AutoFilter(2, 255, 8) }
  Step 'no fill' { $s = New-Data 'NoFill'; [void]$s.Range('A1:D7').AutoFilter(2, $m, 12) }
  Step 'font colour' { $s = New-Data 'FontColour'; [void]$s.Range('A1:D7').AutoFilter(3, 255, 9) }
  Step 'automatic font' { $s = New-Data 'AutoFont'; [void]$s.Range('A1:D7').AutoFilter(3, $m, 13) }
  Step 'icon' { $s = New-Data 'Icon'; [void]$s.Range('A1:D7').AutoFilter(4, $wb.IconSets.Item(1).Item(3), 10) }
  Step 'icon stars' { $s = New-Data 'Stars'; $s.Range('D2:D7').FormatConditions.Item(1).IconSet = $wb.IconSets.Item(18); [void]$s.Range('A1:D7').AutoFilter(4, $wb.IconSets.Item(18).Item(1), 10) }
  Step 'no icon' { $s = New-Data 'NoIcon'; [void]$s.Range('A1:D7').AutoFilter(4, $m, 14) }
  Step 'above average' { $s = New-Data 'Average'; [void]$s.Range('A1:D7').AutoFilter(3, 33, 11) }
  Step 'this year' { $s = New-Data 'ThisYear'; [void]$s.Range('A1:D7').AutoFilter(1, 13, 11) }
  Step 'month' { $s = New-Data 'January'; [void]$s.Range('A1:D7').AutoFilter(1, 21, 11) }
  Step 'date groups' { $s = New-Data 'DateGroups'; [void]$s.Range('A1:D7').AutoFilter(1, $m, 7, [object[]]@(0, '1/1/2025', 1, '1/1/2024', 2, '6/17/2024')) }
  Step 'values' { $s = New-Data 'Values'; [void]$s.Range('A1:D7').AutoFilter(2, [object[]]@('North', 'West'), 7) }
  Step 'table filter' {
    $s = New-Data 'Table'; $lo = $s.ListObjects.Add(1, $s.Range('A1:D7'), $null, 1); $lo.Name = 'Marks'
    [void]$lo.Range.AutoFilter(2, 255, 8); [void]$lo.Range.AutoFilter(1, 13, 11)
    [void]$lo.Sort.SortFields.Add($s.Range('C2:C7'), 0, 2); $lo.Sort.Apply()
  }
  Step 'sorts' {
    $s = New-Data 'Sort'; [void]$s.Range('A1:D7').AutoFilter(); $o = $s.AutoFilter.Sort
    $f = $o.SortFields.Add($s.Range('B1:B7'), 1, 1); $f.SortOnValue.Color = 255
    $f = $o.SortFields.Add($s.Range('C1:C7'), 2, 2); $f.SortOnValue.Color = 255
    $f = $o.SortFields.Add($s.Range('D1:D7'), 3, 1); [void]$f.SetIcon($wb.IconSets.Item(1).Item(2))
    [void]$o.SortFields.Add($s.Range('B1:B7'), 0, 1, 'South,North,West')
    $o.MatchCase = $true; $o.Apply()
  }
  Step 'left to right' {
    $s = New-Data 'LeftRight'; $o = $s.Sort; [void]$o.SortFields.Add($s.Range('A2:D2'), 0, 2)
    $o.SetRange($s.Range('A1:D7')); $o.Header = 2; $o.Orientation = 2; $o.Apply()
  }
  Step 'ignored errors' {
    $s = New-Data 'Ignored'
    $s.Range('F1').NumberFormat = '@'; $s.Range('F1').Value2 = '123'; $s.Range('F1').Errors.Item(3).Ignore = $true
    $s.Range('F2').Formula = '=1/0'; $s.Range('F2').Errors.Item(1).Ignore = $true
    $s.Range('F3').Formula = '=SUM(C3:C7)'; $s.Range('F3').Errors.Item(5).Ignore = $true
    $s.Range('G1:G5').Formula = '=C1*2'; $s.Range('G3').Formula = '=C3*3'; $s.Range('G3').Errors.Item(4).Ignore = $true
    $s.Range('H1').Formula = '=Z99+1'; $s.Range('H1').Errors.Item(7).Ignore = $true
    $s.Range('H2').Formula = '=C2'; $s.Range('H2').Locked = $false; $s.Range('H2').Errors.Item(6).Ignore = $true
  }
  Step 'advanced filter' {
    $s = New-Data 'Advanced'
    $s.Range('F1').Value2 = 'Region'; $s.Range('G1').Value2 = 'Qty'; $s.Range('F2').Value2 = 'North'; $s.Range('G3').Value2 = '>7'
    [void]$s.Range('A1:D7').AdvancedFilter(1, $s.Range('F1:G3'), $m, $false)
  }
  Step 'watches' { foreach ($a in @('Values', 'C3'), @('Advanced', 'A2')) { $s = $wb.Worksheets.Item($a[0]); $s.Activate(); [void]$xl.Watches.Add($s.Range($a[1])) } }
  Step 'names' { [void]$wb.Names.Add('Rate', '=0.2'); [void]$wb.Names.Add('Qty', '=Values!$C$2:$C$7') }
  Step 'iterative' { $xl.Iteration = $true; $xl.MaxIterations = 25; $xl.MaxChange = 0.01; $s = $wb.Worksheets.Item(1); $s.Range('A1').Formula = '=A1+1' }
  Step 'save' { $wb.SaveAs($path, 51) }
  $wb.Close($false)
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
