# Opens workbooks in the installed Microsoft Excel (hidden, own instance, macros disabled, read-only)
# and reports whether Excel accepts them. Windows only; used to prove that saved files are valid.
#   powershell -NoProfile -File scripts/excel/check.ps1 file1.xlsx [file2.xlsx ...]
# One JSON line per file: ok, repaired, error, and counts of what Excel sees. Exit code 1 on any problem.
param([Parameter(Mandatory = $true, ValueFromRemainingArguments = $true)][string[]]$Files)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$bad = 0
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $xl.EnableEvents = $false
  foreach ($f in $Files) {
    $path = (Resolve-Path -LiteralPath $f).Path
    $r = [ordered]@{ file = $path; ok = $false; repaired = $false }
    $since = Get-Date
    try {
      $wb = $xl.Workbooks.Open($path, 0, $true)
      $r.sheets = $wb.Sheets.Count
      $r.repaired = $wb.Name -match '\[Repaired\]' -or [bool]($xl.Caption -match 'Repaired')
      $c = [ordered]@{ tables = 0; charts = 0; pivots = 0; shapes = 0; notes = 0; threaded = 0; sparklines = 0; errors = 0 }
      foreach ($s in $wb.Worksheets) {
        $c.tables += $s.ListObjects.Count; $c.charts += $s.ChartObjects().Count; $c.pivots += $s.PivotTables().Count
        $c.shapes += $s.Shapes.Count; $c.notes += $s.Comments.Count
        try { $c.threaded += $s.CommentsThreaded.Count } catch {}
        try { $c.sparklines += $s.Cells.SparklineGroups.Count } catch {}
        try { $c.errors += $s.UsedRange.SpecialCells(-4123, 16).Count } catch {}
      }
      foreach ($k in $c.Keys) { $r[$k] = $c[$k] }
      $r.ok = $true
      $wb.Close($false)
    } catch { $r.error = $_.Exception.Message }
    # Excel writes a repair log to TEMP when it had to fix a file.
    $log = Get-ChildItem $env:TEMP -Filter 'error*.xml' -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -ge $since } | Select-Object -Last 1
    if ($log) { $r.repaired = $true; $r.repairLog = ([regex]::Matches((Get-Content -Raw $log.FullName), '<(?:repairedRecord|removedPart|removedFeature|repairedPart)[^>]*>([^<]*)') | ForEach-Object { $_.Groups[1].Value }) }
    if (-not $r.ok -or $r.repaired) { $bad++ }
    [pscustomobject]$r | ConvertTo-Json -Compress
  }
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  # Only the instance started here, never one the user has open.
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
if ($bad) { exit 1 }
