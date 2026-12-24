# What Excel makes of the links, connections and queries of saved files (own hidden instance, read-only).
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel/check-data.ps1 [-Refresh] file.xlsx [more.xlsx ...]
# One JSON line per file: repaired, links and their status, connections, queries (name and M), query
# tables, and the texts of up to 60 cells of every sheet. -Refresh updates links and refreshes
# everything first (only for files whose sources are test files on this computer).
param([switch]$Refresh, [Parameter(Mandatory = $true, ValueFromRemainingArguments = $true)][string[]]$Files)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$bad = 0
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $xl.EnableEvents = $false; $xl.AskToUpdateLinks = $false
  foreach ($f in $Files) {
    $path = (Resolve-Path -LiteralPath $f).Path
    $r = [ordered]@{ file = $path; ok = $false; repaired = $false }
    $since = Get-Date
    try {
      $wb = $xl.Workbooks.Open($path, 0, $true)
      $r.repaired = [bool]($wb.Name -match '\[Repaired\]' -or $xl.Caption -match 'Repaired')
      $r.problems = @()
      if ($Refresh) {
        foreach ($l in @($wb.LinkSources(1))) { if ($l) { try { $wb.UpdateLink($l, 1) } catch { $r.problems += "link $l`: $($_.Exception.Message)" } } }
        foreach ($c in $wb.Connections) {
          try { if ($c.Type -eq 1) { $c.OLEDBConnection.BackgroundQuery = $false } elseif ($c.Type -eq 4) { $c.TextConnection.BackgroundQuery = $false } } catch {}
          try { $c.Refresh() } catch { $r.problems += "connection $($c.Name): $($_.Exception.Message)" }
        }
        $xl.CalculateUntilAsyncQueriesDone()
        $xl.CalculateFull()
      }
      $r.links = @(foreach ($l in @($wb.LinkSources(1))) { if ($l) { "$l = $($wb.LinkInfo($l, 3))" } })
      $r.connections = @(foreach ($c in $wb.Connections) { "$($c.Name)|$($c.Type)" })
      $r.queries = @(foreach ($q in $wb.Queries) { @{ name = $q.Name; m = $q.Formula } })
      $r.sheets = [ordered]@{}
      foreach ($s in $wb.Worksheets) { if ($s.Name -like '_Cellar_Metadata*') { continue }
        $u = $s.UsedRange; $texts = [ordered]@{}; $n = 0
        foreach ($cell in $u.Cells) { if ($n -ge 60) { break }; if ($cell.Formula -ne '') { $texts[$cell.Address($false, $false)] = $cell.Text; $n++ } }
        $r.sheets[$s.Name] = [ordered]@{ used = $u.Address($false, $false); tables = @(foreach ($t in $s.ListObjects) { "$($t.Name) $($t.Range.Address($false, $false)) source $($t.SourceType)" }); queryTables = @(foreach ($q in $s.QueryTables) { "$($q.Name) $($q.Connection)" }); cells = $texts }
      }
      $r.ok = $true
      $wb.Close($false)
    } catch { $r.error = $_.Exception.Message }
    $log = Get-ChildItem $env:TEMP -Filter 'error*.xml' -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -ge $since } | Select-Object -Last 1
    if ($log) { $r.repaired = $true; $r.repairLog = Get-Content -Raw $log.FullName }
    if (-not $r.ok -or $r.repaired -or $r.problems.Count) { $bad++ }
    [pscustomobject]$r | ConvertTo-Json -Compress -Depth 6
  }
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
if ($bad) { exit 1 }
