# Opens workbooks in the installed Microsoft Excel (hidden, own instance, macros disabled, read-only)
# and says what it reads of their windows: which sheet, where on the screen, hidden; of every sheet in
# every window split and frozen panes, view, zoom, gridlines, the cell selected and where each pane is scrolled; and the custom views (which are also shown once, to see that Excel can apply them).
#   powershell -NoProfile -File scripts/excel/check-windows.ps1 file1.xlsx [file2.xlsx ...]
# One JSON line per file. Exit code 1 on any problem.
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
    $r = [ordered]@{ file = Split-Path $path -Leaf; ok = $false }
    try {
      $wb = $xl.Workbooks.Open($path, 0, $true)
      if ($wb.Name -match '\[Repaired\]' -or $xl.Caption -match 'Repaired') { throw 'repaired' }
      $r.windows = @(foreach ($w in $wb.Windows) {
        $visible = [int]$w.Visible; if (-not $visible) { $w.Visible = $true }
        [void]$w.Activate(); $first = $w.ActiveSheet.Name
        $place = if ($w.WindowState -eq -4143) { "$($w.Left),$($w.Top) $($w.Width)x$($w.Height) pt" } else { "state $($w.WindowState)" }
        $views = foreach ($v in $w.SheetViews) {
          if ($null -eq $v.Sheet) { continue }
          $v.Sheet.Activate(); $a = $xl.ActiveWindow
          "$($v.Sheet.Name): $(if ($a.FreezePanes) { 'frozen' } elseif ($a.Split) { 'split' } else { 'plain' }) $($a.SplitColumn)x$($a.SplitRow) view $(@('', 'normal', 'breaks', 'pages')[$a.View]) zoom $($a.Zoom) grid $([int]$a.DisplayGridlines) heads $([int]$a.DisplayHeadings) cell $($a.ActiveCell.Address($false, $false)) of $($a.RangeSelection.Address($false, $false)) pane $($a.ActivePane.Index) from $(@(foreach ($n in 1..$a.Panes.Count) { $p = $a.Panes.Item($n); "$($p.ScrollRow)/$($p.ScrollColumn)" }) -join ' ')"
        }
        [ordered]@{ caption = $w.Caption; active = $first; visible = $visible; place = $place; sheets = @($views) }
      })
      $r.views = @(foreach ($v in $wb.CustomViews) {
        $v.Show(); $s = $wb.ActiveSheet; $hidden = 0
        foreach ($n in 1..60) { if ($s.Rows.Item($n).Hidden) { $hidden++ } }
        "$($v.Name): print $([int]$v.PrintSettings) rows $([int]$v.RowColSettings) -> $($s.Name), $hidden rows hidden, area '$($s.PageSetup.PrintArea)', zoom $($xl.ActiveWindow.Zoom), filter $([int]$s.FilterMode)"
      })
      $wb.Close($false); $r.ok = $true
    } catch { $r.error = $_.Exception.Message; $bad++; try { $wb.Close($false) } catch {} }
    ConvertTo-Json $r -Compress -Depth 6
  }
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force }
}
exit $(if ($bad) { 1 } else { 0 })
