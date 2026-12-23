# Reads formatting back through the installed Microsoft Excel (hidden, own instance, macros disabled,
# read-only): rich text runs, theme colours with their tint, gradients, patterns, diagonal borders,
# style names and the theme. Windows only.
#   powershell -NoProfile -File scripts/excel/formatting.ps1 file1.xlsx [file2.xlsx ...]
#   powershell -NoProfile -File scripts/excel/formatting.ps1 -Make fixture.xlsx     writes a test workbook
# One line per file, theme colour, style and cell with something to say; `diff` two outputs to compare files.
[CmdletBinding(PositionalBinding = $false)]
param([string]$Make, [Parameter(ValueFromRemainingArguments = $true)][string[]]$Files)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)

function Format-Color($o) {
  # .Color is BGR; ThemeColor only exists for theme colours.
  $c = [int]$o.Color; $hex = '{0:X2}{1:X2}{2:X2}' -f ($c -band 255), (($c -shr 8) -band 255), (($c -shr 16) -band 255)
  $t = $null; try { $t = $o.ThemeColor } catch {}
  if ($t -is [int] -and $t -gt 0) { return "$hex(theme $t tint $([math]::Round([double]$o.TintAndShade, 2)))" }
  return $hex
}
function Format-Font($f) {
  $x = "$($f.Name) $($f.Size) $(Format-Color $f)"
  if ($f.Bold) { $x += ' bold' }; if ($f.Italic) { $x += ' italic' }; if ($f.Strikethrough) { $x += ' strike' }
  if ($f.Superscript) { $x += ' super' }; if ($f.Subscript) { $x += ' sub' }
  if ($f.Underline -ne -4142) { $x += " underline$($f.Underline)" }
  if ($f.ThemeFont -and $f.ThemeFont -ne 0) { $x += " themefont$($f.ThemeFont)" }
  return $x
}
function Format-Runs($cell) {
  $text = [string]$cell.Value2; $out = @(); $last = $null
  for ($i = 1; $i -le [math]::Min($text.Length, 80); $i++) {
    $f = Format-Font $cell.Characters($i, 1).Font
    if ($f -ne $last) { $out += "@$i $f"; $last = $f }
  }
  return $out -join ' | '
}
function Format-Fill($i) {
  if ($i.Pattern -eq -4142) { return '' }
  if ($i.Pattern -in 4000, 4001) {
    $g = $i.Gradient
    $where = if ($i.Pattern -eq 4000) { "linear $($g.Degree)" } else { "path $($g.RectangleLeft),$($g.RectangleRight),$($g.RectangleTop),$($g.RectangleBottom)" }
    return " fill[$where " + ((1..$g.ColorStops.Count | ForEach-Object { $s = $g.ColorStops.Item($_); "$([math]::Round($s.Position, 2)):$(Format-Color $s)" }) -join ' ') + ']'
  }
  $pc = if ($i.Pattern -eq 1) { '' } else { $k = [int]$i.PatternColor; ' on ' + ('{0:X2}{1:X2}{2:X2}' -f ($k -band 255), (($k -shr 8) -band 255), (($k -shr 16) -band 255)) }
  return " fill[$($i.Pattern) $(Format-Color $i)$pc]"
}
function Format-Borders($cell) {
  $x = ''
  foreach ($b in @{ down = 5; up = 6; left = 7; top = 8; bottom = 9; right = 10 }.GetEnumerator() | Sort-Object Value) {
    $e = $cell.Borders.Item($b.Value)
    if ($e.LineStyle -ne -4142) { $x += " $($b.Key)[$($e.LineStyle)/$($e.Weight) $(Format-Color $e)]" }
  }
  return $x
}
function New-Fixture($path) {
  $wb = $xl.Workbooks.Add(); $s = $wb.Worksheets.Item(1); $s.Name = 'Formats'
  $c = $s.Range('A1'); $c.Value2 = 'Bold red, super2 and theme'; $c.Characters(1, 4).Font.Bold = $true; $c.Characters(6, 3).Font.Color = 255
  $c.Characters(16, 1).Font.Superscript = $true; $c.Characters(22, 5).Font.ThemeColor = 5; $c.Characters(22, 5).Font.TintAndShade = -0.25
  $c = $s.Range('A2'); $c.Value2 = "two`nlines"; $c.WrapText = $true; $c.Characters(5, 5).Font.Size = 16; $c.Characters(5, 5).Font.Name = 'Georgia'; $c.Font.Italic = $true
  $c = $s.Range('A3'); $c.Value2 = 'Whole'; $c.Font.ThemeFont = 1; $c.Font.ThemeColor = 4; $c.Font.Underline = -4119
  $c = $s.Range('B1'); $c.Interior.ThemeColor = 5; $c.Interior.TintAndShade = 0.599993896298105
  $c = $s.Range('B2'); $c.Interior.Pattern = 4000; $c.Interior.Gradient.Degree = 45; $c.Interior.Gradient.ColorStops.Clear()
  $x = $c.Interior.Gradient.ColorStops.Add(0); $x.ThemeColor = 1; $x = $c.Interior.Gradient.ColorStops.Add(0.4); $x.Color = 255; $x = $c.Interior.Gradient.ColorStops.Add(1); $x.ThemeColor = 6; $x.TintAndShade = -0.25
  $c = $s.Range('B3'); $c.Interior.Pattern = 4001; $g = $c.Interior.Gradient; $g.RectangleLeft = 0.5; $g.RectangleRight = 0.5; $g.RectangleTop = 0.5; $g.RectangleBottom = 0.5
  $n = 4; foreach ($p in 9, 12, 10, 11, 13, 14, 15, 16, 17, 18, -4128, -4166, -4121, -4162, -4124, -4125, -4126) { $c = $s.Range("B$n"); try { $c.Interior.Pattern = $p; $c.Interior.PatternColor = 0x3366FF; $c.Interior.ThemeColor = 8; $c.Interior.TintAndShade = 0.8 } catch {}; $n++ }
  $c = $s.Range('C1'); $c.Borders.Item(5).LineStyle = 1; $c.Borders.Item(5).ThemeColor = 5
  $c = $s.Range('C2'); $c.Borders.Item(6).LineStyle = -4119
  $c = $s.Range('C3'); $c.Borders.Item(5).LineStyle = -4115; $c.Borders.Item(6).LineStyle = -4115; $c.Borders.Item(9).LineStyle = 1; $c.Borders.Item(9).Weight = 4; $c.Borders.Item(9).ThemeColor = 9; $c.Borders.Item(9).TintAndShade = 0.4
  $n = 1; foreach ($name in 'Good', 'Bad', 'Heading 1', 'Title', 'Total', 'Currency', 'Percent', 'Accent3', '40% - Accent5', 'Input', 'Note') { $c = $s.Range("D$n"); $c.Value2 = 12.5; $c.Style = $name; $n++ }
  $st = $wb.Styles.Add('My Style'); $st.Font.Bold = $true; $st.Font.ThemeColor = 6; $st.Interior.ThemeColor = 7; $st.Interior.TintAndShade = 0.8; $st.IncludeNumber = $false
  $c = $s.Range("D$n"); $c.Value2 = 'mine'; $c.Style = 'My Style'
  $c = $s.Range("D$($n + 1)"); $c.Value2 = 'mine, own fill'; $c.Style = 'My Style'; $c.Interior.Color = 65535
  $wb.Styles.Item('Good').Font.Size = 14
  $s.Tab.ThemeColor = 5; $s.Tab.TintAndShade = 0.4
  $wb.SaveAs($path, 51); $wb.Close($false)
}

try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $xl.EnableEvents = $false
  if ($Make) { New-Fixture ($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Make)) }
  foreach ($f in $Files) {
    $wb = $xl.Workbooks.Open((Resolve-Path -LiteralPath $f).Path, 0, $true)
    "FILE repaired=$($wb.Name -match '\[Repaired\]' -or [bool]($xl.Caption -match 'Repaired'))"
    $scheme = $wb.Theme.ThemeColorScheme
    'THEME ' + ((1..12 | ForEach-Object { $c = [int]$scheme.Colors($_).RGB; '{0:X2}{1:X2}{2:X2}' -f ($c -band 255), (($c -shr 8) -band 255), (($c -shr 16) -band 255) }) -join ' ') + " major=$($wb.Theme.ThemeFontScheme.MajorFont.Item(1).Name) minor=$($wb.Theme.ThemeFontScheme.MinorFont.Item(1).Name)"
    foreach ($st in $wb.Styles) {
      if (-not $st.BuiltIn -or $st.Name -in 'Normal', 'Good', 'Heading 1') { "STYLE $($st.Name) builtin=$($st.BuiltIn) $(Format-Font $st.Font)$(Format-Fill $st.Interior) parts=$($st.IncludeNumber)/$($st.IncludeFont)/$($st.IncludeAlignment)/$($st.IncludeBorder)/$($st.IncludePatterns)/$($st.IncludeProtection)" }
    }
    foreach ($s in $wb.Worksheets) {
      $tab = ''; try { if ($s.Tab.Color -isnot [bool]) { $tab = Format-Color $s.Tab } } catch {}
      "SHEET $($s.Name) tab=$tab"
      $u = $s.UsedRange
      if ($u.Count -gt 2000) { '  (too large to read cell by cell)'; continue }
      foreach ($c in $u.Cells) {
        $text = $c.Value2 -is [string] -and -not $c.HasFormula
        $font = if ($text -and $c.Value2.Length) { Format-Runs $c } else { Format-Font $c.Font }
        "  $($c.Address($false, $false)) $($c.Style.Name) $font$(Format-Fill $c.Interior)$(Format-Borders $c) $($c.NumberFormat)"
      }
    }
    $wb.Close($false)
  }
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  # Only the instance started here, never one the user has open.
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
