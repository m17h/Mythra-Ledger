# What the installed Microsoft Excel makes of the shapes, controls, checkboxes and comments of a
# workbook: opens it (hidden, own instance, read-only) and prints one JSON line per thing found.
# With -Pdf it also saves the sheets as Excel draws them (one page a sheet), with -SaveAs a copy.
# Windows only.
#   powershell -NoProfile -File scripts/excel/check-shapes.ps1 file.xlsx [-Pdf out.pdf] [-SaveAs copy.xlsx] [-Sheet name]
param([Parameter(Mandatory = $true)][string]$File, [string]$Pdf, [string]$SaveAs, [string]$Sheet)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$path = (Resolve-Path -LiteralPath $File).Path
$full = { param($p) $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p) }
if ($Pdf) { $Pdf = & $full $Pdf }
if ($SaveAs) { $SaveAs = & $full $SaveAs }
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
function Try-Get([scriptblock]$get) { try { & $get } catch { $null } }
function Num($v) { if ($null -eq $v) { $null } else { [Math]::Round([double]$v, 2) } }
function Describe($h, $where) {
  $r = [ordered]@{ sheet = $where; name = $h.Name; type = Try-Get { $h.Type }; auto = Try-Get { $h.AutoShapeType }; box = "$(Num (Try-Get { $h.Left })) $(Num (Try-Get { $h.Top })) $(Num (Try-Get { $h.Width })) $(Num (Try-Get { $h.Height }))"; rot = Num (Try-Get { $h.Rotation }) }
  if (Try-Get { $h.HorizontalFlip }) { $r.flipH = $true }
  if (Try-Get { $h.VerticalFlip }) { $r.flipV = $true }
  if ((Try-Get { $h.Visible }) -eq 0) { $r.hidden = $true }
  $r.placement = Try-Get { $h.Placement }
  if (-not (Try-Get { $h.Locked })) { $r.unlocked = $true }
  $r.alt = Try-Get { $h.AlternativeText }
  $n = Try-Get { $h.Adjustments.Count }
  if ($n) { $r.adjust = (1..$n | ForEach-Object { Num (Try-Get { $h.Adjustments.Item($_) }) }) -join ' ' }
  if (Try-Get { $h.Fill.Visible }) { $r.fill = "$(Try-Get { $h.Fill.Type }) $('{0:X6}' -f (Try-Get { $h.Fill.ForeColor.RGB })) $(Num (Try-Get { $h.Fill.Transparency }))"; if ((Try-Get { $h.Fill.Type }) -eq 3) { $r.stops = Try-Get { $h.Fill.GradientStops.Count } } }
  if (Try-Get { $h.Line.Visible }) { $r.line = "$('{0:X6}' -f (Try-Get { $h.Line.ForeColor.RGB })) $(Num (Try-Get { $h.Line.Weight })) dash $(Try-Get { $h.Line.DashStyle }) ends $(Try-Get { $h.Line.BeginArrowheadStyle })/$(Try-Get { $h.Line.EndArrowheadStyle })" }
  if (Try-Get { $h.Shadow.Visible }) { $r.shadow = "$(Num (Try-Get { $h.Shadow.OffsetX })) $(Num (Try-Get { $h.Shadow.OffsetY })) $(Num (Try-Get { $h.Shadow.Blur }))" }
  if (Try-Get { $h.TextFrame2.HasText }) {
    $t = $h.TextFrame2
    $r.text = ($t.TextRange.Text -replace "`r", '|')
    $r.runs = @(foreach ($u in $t.TextRange.Runs()) { "$($u.Font.Name) $($u.Font.Size) $(if ($u.Font.Bold) { 'b' })$(if ($u.Font.Italic) { 'i' })$(if ($u.Font.UnderlineStyle -gt 0) { 'u' }) $('{0:X6}' -f $u.Font.Fill.ForeColor.RGB)" })
    $r.frame = "a$($t.VerticalAnchor) w$($t.WordWrap) s$($t.AutoSize) p$($t.TextRange.ParagraphFormat.Alignment) $(Num $t.MarginLeft)/$(Num $t.MarginTop)/$(Num $t.MarginRight)/$(Num $t.MarginBottom)"
  }
  $r.linked = Try-Get { $h.DrawingObject.Formula }
  $r.link = Try-Get { $a = $h.Hyperlink; "$($a.Address)#$($a.SubAddress)" }
  $r.macro = Try-Get { $h.OnAction }
  if (Try-Get { $h.Connector }) { $c = $h.ConnectorFormat; $r.glue = "$(if ($c.BeginConnected) { "$($c.BeginConnectedShape.Name):$($c.BeginConnectionSite)" }) > $(if ($c.EndConnected) { "$($c.EndConnectedShape.Name):$($c.EndConnectionSite)" })" }
  if ((Try-Get { $h.Type }) -eq 8) {
    $c = Try-Get { $h.ControlFormat }
    $r.control = Try-Get { $h.FormControlType }
    foreach ($k in 'LinkedCell', 'ListFillRange', 'Value', 'Min', 'Max', 'SmallChange', 'LargeChange', 'DropDownLines', 'ListIndex', 'MultiSelect', 'ListCount') { $v = Try-Get { $c.$k }; if ($null -ne $v -and "$v" -ne '') { $r[$k] = "$v" } }
    $r.text = Try-Get { $h.TextFrame.Characters().Text }
  }
  if ((Try-Get { $h.Type }) -eq 6) { $r.members = @(foreach ($m in $h.GroupItems) { "$($m.Name) $(Num $m.Left) $(Num $m.Top) $(Num $m.Width) $(Num $m.Height)" }) }
  foreach ($k in @($r.Keys)) { if ($null -eq $r[$k] -or $r[$k] -eq '') { $r.Remove($k) } }
  [pscustomobject]$r | ConvertTo-Json -Compress -Depth 4
}
$since = Get-Date
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $xl.EnableEvents = $false
  $wb = $xl.Workbooks.Open($path, 0, $true)
  $log = Get-ChildItem $env:TEMP -Filter 'error*.xml' -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -ge $since } | Select-Object -Last 1
  if ($log -or $wb.Name -match '\[Repaired\]' -or $xl.Caption -match 'Repaired') { '{"repaired":true}'; if ($log) { ([regex]::Matches((Get-Content -Raw $log.FullName), '<(?:repairedRecord|removedPart|removedFeature|repairedPart)[^>]*>([^<]*)') | ForEach-Object { $_.Groups[1].Value }) } }
  foreach ($s in $wb.Worksheets) {
    if ($Sheet -and $s.Name -ne $Sheet) { continue }
    foreach ($h in $s.Shapes) { if ((Try-Get { $h.Type }) -ne 4) { Describe $h $s.Name } }
    foreach ($c in $s.UsedRange.Cells) { if ((Try-Get { $c.CellControl.Type }) -gt 0) { [pscustomobject][ordered]@{ sheet = $s.Name; checkbox = $c.Address($false, $false); value = $c.Value2; formula = $(if ($c.HasFormula) { $c.Formula }) } | ConvertTo-Json -Compress } }
    foreach ($c in $s.CommentsThreaded) {
      [pscustomobject][ordered]@{ sheet = $s.Name; thread = $c.Parent.Address($false, $false); author = $c.Author.Name; text = $c.Text(); date = "$($c.Date)"; resolved = $c.Resolved; replies = @(foreach ($q in $c.Replies) { "$($q.Author.Name): $($q.Text())" }) } | ConvertTo-Json -Compress
    }
    foreach ($c in $s.Comments) {
      if (Try-Get { $c.Parent.CommentThreaded }) { continue }
      $h = $c.Shape
      [pscustomobject][ordered]@{ sheet = $s.Name; note = $c.Parent.Address($false, $false); author = $c.Author; text = $c.Text(); visible = $c.Visible; box = "$(Num $h.Left) $(Num $h.Top) $(Num $h.Width) $(Num $h.Height)"; fill = '{0:X6}' -f $h.Fill.ForeColor.RGB; font = "$(Try-Get { $h.TextFrame.Characters(1, 1).Font.Name }) $(Try-Get { $h.TextFrame.Characters(1, 1).Font.Size }) bold $(Try-Get { $h.TextFrame.Characters(1, 1).Font.Bold })" } | ConvertTo-Json -Compress
    }
  }
  if ($Pdf) { foreach ($w in $wb.Worksheets) { $w.PageSetup.Zoom = $false; $w.PageSetup.FitToPagesWide = 1; $w.PageSetup.FitToPagesTall = 1; $w.PageSetup.Orientation = 2 }; $wb.ExportAsFixedFormat(0, $Pdf) }
  if ($SaveAs) { $wb.SaveAs($SaveAs, 51) }
  $wb.Close($false)
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  # Only the instance started here, never one the user has open.
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
