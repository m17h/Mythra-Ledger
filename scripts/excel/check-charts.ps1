# What the installed Microsoft Excel makes of the charts of a workbook: opens it (hidden, own
# instance, read-only), prints one JSON line per chart (type, series, trendlines, axes ...) and,
# with -Png, saves Excel's own picture of each. Windows only.
#   powershell -NoProfile -File scripts/excel/check-charts.ps1 file.xlsx [-Png folder] [-SaveAs copy.xlsx]
param([Parameter(Mandatory = $true)][string]$File, [string]$Png, [string]$SaveAs)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$path = (Resolve-Path -LiteralPath $File).Path
if ($Png) { [void](New-Item -ItemType Directory -Force $Png); $Png = (Resolve-Path -LiteralPath $Png).Path }
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
function Try-Get([scriptblock]$get) { try { & $get } catch { $null } }
function Describe($ch, $where) {
  $r = [ordered]@{ sheet = $where; type = Try-Get { $ch.ChartType }; title = Try-Get { if ($ch.HasTitle) { $ch.ChartTitle.Text } }; legend = Try-Get { if ($ch.HasLegend) { $ch.Legend.Position } } }
  $r.pivot = Try-Get { $ch.PivotLayout.PivotTable.Name }
  $r.table = Try-Get { if ($ch.HasDataTable) { $true } }
  $list = @()
  $n = Try-Get { $ch.FullSeriesCollection().Count }
  for ($i = 1; $i -le $n; $i++) {
    $s = $ch.FullSeriesCollection($i)
    $x = [ordered]@{ name = Try-Get { $s.Name }; type = Try-Get { $s.ChartType }; formula = Try-Get { $s.Formula }; axis = Try-Get { $s.AxisGroup } }
    $t = Try-Get { $s.Trendlines().Count }
    if ($t) { $x.trend = @(for ($k = 1; $k -le $t; $k++) { $l = $s.Trendlines($k); [ordered]@{ type = $l.Type; forward = Try-Get { $l.Forward2 }; equation = $l.DisplayEquation; r2 = $l.DisplayRSquared; label = Try-Get { $l.DataLabel.Text } } }) }
    if (Try-Get { $s.HasErrorBars }) { $x.errorBars = $true }
    if (Try-Get { $s.HasDataLabels }) { $x.labels = Try-Get { $s.Points(1).DataLabel.Text }; $x.labelPos = Try-Get { $s.DataLabels().Position } }
    $x.values = Try-Get { ($s.Values | Select-Object -First 4) -join ';' }
    $list += $x
  }
  $r.series = $list
  $axes = @()
  foreach ($g in 1, 2) { foreach ($k in 1, 2) {
    if (-not (Try-Get { $ch.HasAxis($k, $g) })) { continue }
    $a = Try-Get { $ch.Axes($k, $g) }
    if (-not $a) { continue }
    $o = [ordered]@{ kind = "$k/$g"; title = Try-Get { if ($a.HasTitle) { $a.AxisTitle.Text } }; reverse = Try-Get { $a.ReversePlotOrder }; format = Try-Get { $a.TickLabels.NumberFormat } }
    $min = Try-Get { $a.MinimumScale }
    if ($null -ne $min) { $o.min = $min; $o.max = Try-Get { $a.MaximumScale }; $o.major = Try-Get { $a.MajorUnit }; $o.log = Try-Get { $a.ScaleType -eq -4133 }; $o.units = Try-Get { $a.DisplayUnit }; $o.autoMin = Try-Get { $a.MinimumScaleIsAuto }; $o.autoMax = Try-Get { $a.MaximumScaleIsAuto } }
    if (Try-Get { $a.HasMinorGridlines }) { $o.minorGrid = $true }
    $axes += $o
  } }
  $r.axes = $axes
  if ($Png) { $script:count++; $f = Join-Path $Png ('{0:d2}.png' -f $script:count); $r.png = Try-Get { [void]$ch.Export($f, 'PNG'); Split-Path $f -Leaf } }
  [pscustomobject]$r | ConvertTo-Json -Compress -Depth 6
}
$count = 0
try {
  $xl.Visible = [bool]$Png; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $xl.EnableEvents = $false
  $wb = $xl.Workbooks.Open($path, 0, $true)
  if ($wb.Name -match '\[Repaired\]' -or $xl.Caption -match 'Repaired') { '{"repaired":true}' }
  foreach ($s in $wb.Worksheets) { if ($s.Visible -ne -1) { continue }; if ($Png) { $s.Activate() }; foreach ($o in $s.ChartObjects()) { if ($Png) { [void]$o.Activate() }; Describe $o.Chart $s.Name } }
  foreach ($c in $wb.Charts) { if ($Png) { $c.Activate() }; Describe $c "[$($c.Name)]" }
  if ($SaveAs) { $wb.SaveAs($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($SaveAs), 51) }
  $wb.Close($false)
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
