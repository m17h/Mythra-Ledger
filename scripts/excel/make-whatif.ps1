# Creates a workbook with what-if tools the installed Microsoft Excel made itself: data tables, scenarios
# (and their reports), a Solver model with its reports, a forecast sheet, Consolidate and the Analysis
# ToolPak. For tests of import and saving, and to compare layouts and numbers. Windows only.
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel/make-whatif.ps1 out.xlsx
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out)
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$none = [Type]::Missing
function Step($name, [scriptblock]$do) { try { $x = & $do; "ok   $name $x" } catch { "FAIL $name : $($_.Exception.Message)" } }
function Put($s, $at, $rows) {
  $r = $s.Range($at).Row; $c = $s.Range($at).Column
  foreach ($row in $rows) { $k = $c; foreach ($v in $row) { if ($v -is [string]) { $s.Cells.Item($r, $k).Formula = $v } elseif ($null -ne $v) { $s.Cells.Item($r, $k).Value2 = [double]$v }; $k++ }; $r++ }
}
function NewSheet($name) { $s = $wb.Worksheets.Add($none, $wb.Worksheets.Item($wb.Worksheets.Count)); $s.Name = $name; $s }
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
  $lib = $xl.LibraryPath
  Step 'solver add-in' { $script:solver = $xl.Workbooks.Open("$lib\SOLVER\SOLVER.XLAM"); $script:solver.RunAutoMacros(1) }
  Step 'toolpak' { [void]$xl.RegisterXLL("$lib\Analysis\ANALYS32.XLL"); $script:atp = $xl.Workbooks.Open("$lib\Analysis\ATPVBAEN.XLAM"); $script:atp.RunAutoMacros(1) }
  $wb = $xl.Workbooks.Add()
  $t = $wb.Worksheets.Item(1); $t.Name = 'Tables'
  Put $t 'A1' @(@('Price', 200000), @('Rate', 0.06), @('Years', 30), @('Payment', '=-PMT(B2/12,B3*12,B1)'))
  Put $t 'D1' @(@($null, '=B4', '=E1*2'), @(0.05), @(0.06), @(0.07))
  Put $t 'D7' @(@('=B4', 100000, 200000, 300000), @(15), @(30))
  Put $t 'D12' @(@($null, 0.05, 0.06), @('=B4'))
  Step 'column table' { [void]$t.Range('D1:F4').Table($none, $t.Range('B2')) }
  Step 'two-variable' { [void]$t.Range('D7:G9').Table($t.Range('B1'), $t.Range('B3')) }
  Step 'row table' { [void]$t.Range('D12:F13').Table($t.Range('B2'), $none) }
  Step 'copy' { [void]$t.Range('D7:G9').Copy($t.Range('J7')); "J8+1: $($t.Range('K8').Formula) array $($t.Range('K8').HasArray)" }
  Step 'deleted input' { $u = NewSheet 'Deleted'; Put $u 'A1' @(@(1, '=A1*2')); Put $u 'C3' @(@($null, '=B1'), @(5), @(6)); [void]$u.Range('C3:D5').Table($none, $u.Range('A1')); [void]$u.Columns('A').Delete(); $u.Range('C4').Formula + " " + $u.Range('C4').Text }
  $s = NewSheet 'Scenarios'
  Put $s 'A1' @(@('Units', 100), @('Price', 5), @('Cost', 300), @('Profit', '=B1*B2-B3'))
  [void]$wb.Names.Add('Profit', '=Scenarios!$B$4')
  Step 'scenarios' {
    [void]$s.Scenarios().Add('Best case', $s.Range('B1:B2'), @(150, 6), 'Made by the fixture', $true, $false)
    [void]$s.Scenarios().Add('Worst case', $s.Range('B1:B2'), @(60, 4.5), 'Second one', $false, $true)
    [void]$s.Scenarios().Add('Costs', $s.Range('B3'), @(250), $none, $true, $false)
  }
  Step 'scenario summary' { [void]$s.Scenarios().CreateSummary(1, $s.Range('B4')) }
  Step 'scenario pivot' { [void]$s.Scenarios().CreateSummary(-4148, $s.Range('B4')) }
  $l = NewSheet 'Solver'
  Put $l 'A1' @(@('x', 0), @('y', 0), @('Profit', '=3*B1+5*B2'), @('Plant 1', '=B1', 4), @('Plant 2', '=2*B2', 12), @('Plant 3', '=3*B1+2*B2', 18))
  Step 'solver LP' {
    $l.Activate()
    [void]$xl.Run('Solver.xlam!SolverReset')
    [void]$xl.Run('Solver.xlam!SolverOk', '$B$3', 1, 0, '$B$1:$B$2', 2, 'Simplex LP')
    [void]$xl.Run('Solver.xlam!SolverAdd', '$B$4:$B$6', 1, '$C$4:$C$6')
    [void]$xl.Run('Solver.xlam!SolverAdd', '$B$1', 4, 'integer')
    [void]$xl.Run('Solver.xlam!SolverDelete', '$B$1', 4, 'integer')
    $r = $xl.Run('Solver.xlam!SolverSolve', $true)
    [void]$xl.Run('Solver.xlam!SolverFinish', 1, @(1, 2, 3))
    "result $r x=$($l.Range('B1').Value2) y=$($l.Range('B2').Value2)"
  }
  Step 'solver save' { $l.Activate(); [void]$xl.Run('Solver.xlam!SolverSave', '$E$1:$E$5'); (1..8 | % { $l.Cells.Item($_,5).Formula + " -> " + $l.Cells.Item($_,5).Text }) -join "; " }
  $n = NewSheet 'SolverNL'
  Put $n 'A1' @(@('x', 1), @('y', 2), @('f', '=(B1-3)^2+(B2+1)^2'), @('sum', '=B1+B2'))
  Step 'solver NL' {
    $n.Activate()
    [void]$xl.Run('Solver.xlam!SolverReset')
    [void]$xl.Run('Solver.xlam!SolverOk', '$B$3', 2, 0, '$B$1:$B$2', 1, 'GRG Nonlinear')
    [void]$xl.Run('Solver.xlam!SolverAdd', '$B$4', 3, '5')
    [void]$xl.Run('Solver.xlam!SolverAdd', '$B$1', 4, 'integer')
    [void]$xl.Run('Solver.xlam!SolverAdd', '$B$1', 1, '100')
    [void]$xl.Run('Solver.xlam!SolverDelete', '$B$1', 4, 'integer')
    $r = $xl.Run('Solver.xlam!SolverSolve', $true)
    [void]$xl.Run('Solver.xlam!SolverFinish', 1, @(1, 2, 3))
    "result $r x=$($n.Range('B1').Value2) y=$($n.Range('B2').Value2)"
  }
  $f = NewSheet 'Series'
  Put $f 'A1' @(, @('Month', 'Sales'))
  for ($i = 0; $i -lt 24; $i++) { $f.Cells.Item($i + 2, 1).Value2 = [double](([datetime]'2024-01-01').AddMonths($i) - [datetime]'1899-12-30').Days; $f.Cells.Item($i + 2, 2).Value2 = [double](100 + 3 * $i + 20 * [math]::Round([math]::Sin(2 * [math]::PI * $i / 12), 6)) }
  $f.Range('A2:A25').NumberFormat = 'yyyy-mm-dd'
  Step 'forecast sheet' { [void]$wb.CreateForecastSheet($f.Range('A1:A25'), $f.Range('B1:B25'), $none, $none, 0.95, 0, 1, 1, 1, $true); $wb.ActiveSheet.Name = 'Forecast' }
  $c1 = NewSheet 'East'; Put $c1 'A1' @(@('Item', 'Q1', 'Q2'), @('Pear', 1, 2), @('Apple', 3, 4))
  $c2 = NewSheet 'West'; Put $c2 'A1' @(@('Item', 'Q2', 'Q1'), @('Apple', 10, 20), @('Fig', 30, 40))
  $c3 = NewSheet 'Consolidated'
  Step 'consolidate linked' { [void]$c3.Range('A1').Consolidate(@('East!R1C1:R3C3', 'West!R1C1:R3C3'), -4157, $true, $true, $true) }
  $c4 = NewSheet 'Consolidated2'
  Step 'consolidate' { [void]$c4.Range('A1').Consolidate(@('East!R1C1:R3C3', 'West!R1C1:R3C3'), -4106, $true, $true, $false) }
  # ----- Analysis ToolPak -----
  $a = NewSheet 'Sample'
  $data = @(@('Y', 'X1', 'X2'), @(12.1, 1, 5), @(14.9, 2, 3), @(18.2, 3, 6), @(19.5, 4, 2), @(24.4, 5, 7), @(25.1, 6, 1), @(30.3, 7, 8), @(31.2, 8, 4))
  Put $a 'A1' $data
  Put $a 'E1' @(@($null, 'A', 'B'), @('T1', 10, 14), @('T1', 12, 15), @('T2', 8, 19), @('T2', 9, 21), @('T3', 20, 11), @('T3', 22, 13))
  Put $a 'I1' @(@('Bin'), @(15), @(20), @(25))
  $o = NewSheet 'ToolPak'
  $wb.Activate(); $o.Activate()
  function At($r, $c) { $o.Cells.Item($r, $c) }
  $Y = $a.Range('A1:A9'); $X = $a.Range('B1:C9'); $all = $a.Range('A1:C9')
  Step 'Descr' { [void]$xl.Run('ATPVBAEN.XLAM!Descr', $all, (At 1 1), 'C', $true, $true, 1, 1, 95) }
  Step 'Mcorrel' { [void]$xl.Run('ATPVBAEN.XLAM!Mcorrel', $all, (At 1 10), 'C', $true) }
  Step 'Mcovar' { [void]$xl.Run('ATPVBAEN.XLAM!Mcovar', $all, (At 8 10), 'C', $true) }
  Step 'Regress' { [void]$xl.Run('ATPVBAEN.XLAM!Regress', $Y, $X, $false, $true, 90, (At 25 1), $true, $true, $false, $false, (At 25 1), $true) }
  Step 'Ttestm' { [void]$xl.Run('ATPVBAEN.XLAM!Pttestm', $a.Range('A1:A9'), $a.Range('B1:B9'), (At 1 16), $true, 0.05, 10) }
  Step 'Ttest2' { [void]$xl.Run('ATPVBAEN.XLAM!Pttestv', $a.Range('A1:A9'), $a.Range('B1:B9'), (At 18 16), $true, 0.05, 10) }
  Step 'Ttestv' { [void]$xl.Run('ATPVBAEN.XLAM!Ttestm', $a.Range('A1:A9'), $a.Range('B1:B9'), (At 35 16), $true, 0.05, 10) }
  Step 'Ztest' { [void]$xl.Run('ATPVBAEN.XLAM!Ztestm', $a.Range('A1:A9'), $a.Range('B1:B9'), (At 52 16), $true, 0.05, 10, 48, 6) }
  Step 'Ftest' { [void]$xl.Run('ATPVBAEN.XLAM!Ftestv', $a.Range('A1:A9'), $a.Range('B1:B9'), (At 68 16), $true, 0.05) }
  Step 'Anova1' { [void]$xl.Run('ATPVBAEN.XLAM!Anova1', $all, (At 1 21), 'C', $true, 0.05) }
  Step 'Anova2' { [void]$xl.Run('ATPVBAEN.XLAM!Anova2', $a.Range('E1:G7'), (At 20 21), 2, 0.05) }
  Step 'Anova3' { [void]$xl.Run('ATPVBAEN.XLAM!Anova3', $a.Range('E1:G7'), (At 60 21), $true, 0.05) }
  Step 'Histogram' { [void]$xl.Run('ATPVBAEN.XLAM!Histogram', $a.Range('A1:A9'), (At 1 30), $a.Range('I1:I4'), $true, $true, $true, $true) }
  Step 'save' { $wb.SaveAs($path, 51) }
  Step 'Moveavg' { [void]$xl.Run('ATPVBAEN.XLAM!Moveavg', $a.Range('A2:A9'), (At 20 30), 3, $true, $false, $false) }
  Step 'Expon' { [void]$xl.Run('ATPVBAEN.XLAM!Expon', $a.Range('A2:A9'), (At 30 30), 0.3, $true, $false, $false) }
  Step 'RankPerc' { [void]$xl.Run('ATPVBAEN.XLAM!Rankperc', $a.Range('A1:C9'), (At 40 30), 'C', $true) }
  Step 'Fourier' { [void]$xl.Run('ATPVBAEN.XLAM!Fourier', $a.Range('A2:A9'), (At 60 30), $false, $false) }
  Step 'Sample' { [void]$xl.Run('ATPVBAEN.XLAM!Sample', $a.Range('A1:A9'), (At 70 30), 'P', 3, $true) }
  Step 'save' { $wb.SaveAs($path, 51) }
  $wb.Close($false)
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
