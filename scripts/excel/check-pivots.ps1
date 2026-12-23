# Opens a workbook in the installed Microsoft Excel (hidden, own instance, read-only), refreshes every
# PivotTable and reports whether it still shows the same. Proves that PivotTables written by the app
# are real ones whose numbers Excel agrees with. Windows only.
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel/check-pivots.ps1 file.xlsx [-Against other.xlsx] [-NoRefresh]
# -Against also compares each PivotTable with the one of the same name in another workbook.
# One JSON line per PivotTable that differs, then a summary. Exit code 1 on any difference or repair.
param([Parameter(Mandatory = $true)][string]$File, [string]$Against, [switch]$NoRefresh)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$bad = 0; $n = 0

# Address and values of a report, one text per cell.
function Read-Pivot($pt) {
  $range = $pt.TableRange2
  $v = $range.Value2
  $out = [ordered]@{}
  $r0 = $range.Row; $c0 = $range.Column
  if ($range.Cells.Count -eq 1) { $out["R${r0}C${c0}"] = [string]$v; return $out }
  $rows = $v.GetLength(0); $cols = $v.GetLength(1)
  for ($r = 1; $r -le $rows; $r++) { for ($c = 1; $c -le $cols; $c++) {
    $x = $v[$r, $c]
    if ($null -eq $x -or $x -eq '') { continue }
    $out["R$($r0 + $r - 1)C$($c0 + $c - 1)"] = if ($x -is [double]) { $x.ToString('G10', [Globalization.CultureInfo]::InvariantCulture) } else { [string]$x }
  } }
  return $out
}
function Compare-Pivot($name, $what, $a, $b) {
  $diff = @(@($a.Keys) + @($b.Keys) | Sort-Object -Unique | Where-Object { $a[$_] -cne $b[$_] })
  if (-not $diff.Count) { return }
  $script:bad++
  [pscustomobject][ordered]@{ pivot = $name; differs = $what; cells = $diff.Count; first = @($diff | Select-Object -First 4 | ForEach-Object { "$_ '$($a[$_])' / '$($b[$_])'" }) } | ConvertTo-Json -Compress
}

try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $xl.EnableEvents = $false
  $since = Get-Date
  $other = @{}
  if ($Against) {
    $wb = $xl.Workbooks.Open((Resolve-Path -LiteralPath $Against).Path, 0, $true)
    foreach ($s in $wb.Worksheets) { foreach ($pt in $s.PivotTables()) { $other[$pt.Name] = Read-Pivot $pt } }
    $wb.Close($false)
  }
  $wb = $xl.Workbooks.Open((Resolve-Path -LiteralPath $File).Path, 0, $true)
  if ($wb.Name -match '\[Repaired\]') { $bad++; '{"repaired":true}' }
  $before = [ordered]@{}
  foreach ($s in $wb.Worksheets) { foreach ($pt in $s.PivotTables()) {
    $n++
    $before[$pt.Name] = Read-Pivot $pt
    if ($Against) { if ($other.ContainsKey($pt.Name)) { Compare-Pivot $pt.Name 'other file' $other[$pt.Name] $before[$pt.Name] } else { $bad++; "{`"pivot`":`"$($pt.Name)`",`"differs`":`"not in the other file`"}" } }
  } }
  if ($Against) { foreach ($k in $other.Keys) { if (-not $before.Contains($k)) { $bad++; "{`"pivot`":`"$k`",`"differs`":`"missing here`"}" } } }
  if (-not $NoRefresh) {
    foreach ($s in $wb.Worksheets) { foreach ($pt in $s.PivotTables()) {
      try { [void]$pt.PivotCache().Refresh(); Compare-Pivot $pt.Name 'refresh' $before[$pt.Name] (Read-Pivot $pt) }
      catch { $bad++; [pscustomobject]@{ pivot = $pt.Name; error = $_.Exception.Message } | ConvertTo-Json -Compress }
    } }
  }
  $wb.Close($false)
  $log = Get-ChildItem $env:TEMP -Filter 'error*.xml' -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -ge $since } | Select-Object -Last 1
  if ($log) { $bad++; [pscustomobject]@{ repairLog = @([regex]::Matches((Get-Content -Raw $log.FullName), '<(?:repairedRecord|removedPart|removedFeature|repairedPart)[^>]*>([^<]*)') | ForEach-Object { $_.Groups[1].Value }) } | ConvertTo-Json -Compress }
  "{`"pivots`":$n,`"problems`":$bad}"
} catch { $bad++; [pscustomobject]@{ error = $_.Exception.Message } | ConvertTo-Json -Compress
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  # Only the instance started here, never one the user has open.
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
if ($bad) { exit 1 }
