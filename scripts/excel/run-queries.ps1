# Lets the installed Excel calculate queries in M (own hidden instance), to compare its results with ours.
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel/run-queries.ps1 cases.json result.json
# cases.json: [{ "name", "m" }, …]; the first ones may be used by later ones. result.json: name → { heads, rows } or an error.
param([Parameter(Mandatory = $true)][string]$Cases, [Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$list = Get-Content -Raw -Encoding UTF8 -LiteralPath $Cases | ConvertFrom-Json
$res = [ordered]@{}
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $xl.EnableEvents = $false; $xl.ScreenUpdating = $false
  $wb = $xl.Workbooks.Add()
  foreach ($c in $list) { if (-not $c.m.StartsWith('NO ')) { [void]$wb.Queries.Add($c.name, $c.m) } }
  foreach ($c in $list) {
    if ($c.m.StartsWith('NO ')) { continue }
    $s = $wb.Worksheets.Add()
    try {
      $lo = $s.ListObjects.Add(0, "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=$($c.name);Extended Properties=`"`"", [Type]::Missing, 1, $s.Range('A1'))
      $qt = $lo.QueryTable; $qt.CommandType = 2; $qt.CommandText = @("SELECT * FROM [$($c.name)]"); $qt.BackgroundQuery = $false
      [void]$qt.Refresh($false)
      $v = $lo.Range.Value2; $n = $lo.Range.Rows.Count; $w = $lo.Range.Columns.Count
      $rows = for ($i = 1; $i -le $n; $i++) { , @(for ($j = 1; $j -le $w; $j++) { $x = if ($n * $w -eq 1) { $v } else { $v[$i, $j] }; if ($x -is [int]) { '#ERR' } else { $x } }) }
      $res[$c.name] = @{ rows = @($rows) }
    } catch { $res[$c.name] = "$($_.Exception.Message)" }
  }
  $wb.Close($false)
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -eq 'EXCEL' } | Stop-Process -Force -Confirm:$false }
}
[IO.File]::WriteAllText($Out, ($res | ConvertTo-Json -Depth 6 -Compress), (New-Object Text.UTF8Encoding $false))
