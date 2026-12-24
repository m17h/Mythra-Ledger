# Lets the installed Microsoft Excel write the same workbook in each file type it knows, password-protected
# files, and what Excel itself reads from them (<file>.json), to compare Mythra Ledger's readers with.
# Windows only. Own hidden instance; needs no sign-in and touches neither open workbooks nor the clipboard.
#   powershell -NoProfile -File scripts/excel/make-formats.ps1 outDir
# The passwords are throwaway ones: 'test-pass' (open, sheets, structure), 'mod-pass' (modify).
param([Parameter(Mandatory = $true)][string]$Dir)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$out = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Dir)
New-Item -ItemType Directory -Force $out | Out-Null
$none = [Type]::Missing
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
function Step($name, [scriptblock]$do) { try { . $do; "ok   $name" } catch { "FAIL $name : $($_.Exception.Message)" } }
# (Assigning Value2 with changing types trips PowerShell's call cache.)
function Put($cell, $value) { [void][System.__ComObject].InvokeMember('Value2', 'SetProperty', $null, $cell, [object[]]@(, $(if ($value -is [psobject]) { $value.PSObject.BaseObject } else { $value }))) }
function Save($book, $name, $format, $open = $none, $modify = $none, $advice = $none) { Remove-Item (Join-Path $out $name) -Force -ErrorAction SilentlyContinue; $book.SaveAs((Join-Path $out $name), $format, $open, $modify, $advice) }
# What Excel reads from a file: every used cell with its value, formula and look, and the sheets' settings.
function Dump($name, $open = $none) {
  $b = $xl.Workbooks.Open((Join-Path $out $name), 0, $true, $none, $open, $none, $true)
  try {
    $sheets = foreach ($s in $b.Worksheets) {
      $cells = foreach ($c in $s.UsedRange.Cells) {
        $empty = $null -eq $c.Value2
        if ($empty -and $c.Interior.Pattern -eq -4142 -and $c.Borders.Item(9).LineStyle -eq -4142) { continue }
        [ordered]@{ a = $c.Address($false, $false); v = $(if ($c.Value2 -is [int]) { $c.Text } else { $c.Value2 }); err = ($c.Value2 -is [int]); f = $(if ($c.HasFormula) { $c.Formula } else { $null }); arr = $(if ($c.HasArray) { $c.CurrentArray.Address($false, $false) } else { $null }); nf = $c.NumberFormat
          b = $c.Font.Bold; i = $c.Font.Italic; u = $c.Font.Underline; st = $c.Font.Strikethrough; sz = $c.Font.Size; fn = $c.Font.Name; fc = $c.Font.Color; bg = $(if ($c.Interior.Pattern -eq -4142) { $null } else { $c.Interior.Color }); pat = $c.Interior.Pattern
          ha = $c.HorizontalAlignment; va = $c.VerticalAlignment; wrap = $c.WrapText; ori = $c.Orientation; ind = $c.IndentLevel; bb = $c.Borders.Item(9).LineStyle; bw = $c.Borders.Item(9).Weight; lock = $c.Locked; hid = $c.FormulaHidden }
      }
      $cols = 1..8 | ForEach-Object { [ordered]@{ w = $s.Columns.Item($_).ColumnWidth; hidden = $s.Columns.Item($_).Hidden } }
      $rows = 1..24 | ForEach-Object { [ordered]@{ h = $s.Rows.Item($_).RowHeight; hidden = $s.Rows.Item($_).Hidden } }
      [ordered]@{ name = $s.Name; visible = $s.Visible; protected = $s.ProtectContents; cells = @($cells); cols = $cols; rows = $rows; links = @(foreach ($h in $s.Hyperlinks) { [ordered]@{ a = $h.Range.Address($false, $false); to = $h.Address; sub = $h.SubAddress } }); notes = @(foreach ($n in $s.Comments) { [ordered]@{ a = $n.Parent.Address($false, $false); text = $n.Text() } }); filter = $(if ($s.AutoFilterMode) { $s.AutoFilter.Range.Address($false, $false) } else { $null }); cf = $s.Cells.FormatConditions.Count }
    }
    $names = foreach ($n in $b.Names) { [ordered]@{ name = $n.Name; to = $n.RefersTo; visible = $n.Visible } }
    $json = [ordered]@{ date1904 = $b.Date1904; structure = $b.ProtectStructure; sheets = @($sheets); names = @($names) } | ConvertTo-Json -Depth 6 -Compress
    [IO.File]::WriteAllText((Join-Path $out "$name.json"), $json, (New-Object Text.UTF8Encoding $false))
  } finally { $b.Close($false) }
}

try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AskToUpdateLinks = $false; $xl.EnableEvents = $false
  $wb = $xl.Workbooks.Add(); while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item(2).Delete() }
  $d = $wb.Worksheets.Item(1); $d.Name = 'Data'
  Step 'values' {
    $rows = @(@('Date','Region','Item','Qty','Price','Total'), @(45292,'North','Apple',5,1.5), @(45330.75,'South','Pear',7,2.25), @(45371,'North','Pear',-3,2.25), @(45410,'West','Apple',9,1.5), @(45460,'South','Fig',4,4), @(45502,'West','Fig',6,1234567.891))
    for ($r = 0; $r -lt 7; $r++) { for ($c = 0; $c -lt $rows[$r].Count; $c++) { Put $d.Cells.Item($r + 1, $c + 1) $rows[$r][$c] } }
    $d.Range('F2:F7').Formula = '=D2*E2'
    Put $d.Range('A9') $true; Put $d.Range('B9') $false; $d.Range('C9').Formula = '=1/0'; $d.Range('D9').Formula = '=NA()'; Put $d.Range('E9') 1e-7; Put $d.Range('F9') 123456789012
    Put $d.Range('A10') 'text 007'; $d.Range('B10').NumberFormat = '@'; $d.Range('B10').Value2 = '007'
    $d.Range('C10').Value2 = 'Gr' + [char]0xFC + [char]0xDF + 'e ' + [char]0x65E5 + [char]0x672C + ' ' + [char]0xD83D + [char]0xDE00; $d.Range('D10').Value2 = "two`nlines"
    $d.Range('E10').Value2 = ('long text ' * 1200); $d.Range('F10').Value2 = '<a & "b">'
  }
  Step 'formats' {
    $d.Range('A2:A7').NumberFormat = 'yyyy-mm-dd'; $d.Range('A3').NumberFormat = 'm/d/yyyy h:mm'; $d.Range('E2:F7').NumberFormat = '#,##0.00_);[Red](#,##0.00)'; $d.Range('D2:D7').NumberFormat = '0'; $d.Range('E9').NumberFormat = '0.00E+00'; $d.Range('F9').NumberFormat = '"kg "#,##0'
    $h = $d.Range('A1:F1'); $h.Font.Bold = $true; $h.Font.Color = 0xFFFFFF; $h.Interior.Color = 0xC47244; $h.HorizontalAlignment = -4108; $h.Borders.Item(9).LineStyle = 1; $h.Borders.Item(9).Weight = 4
    $d.Range('B2').Font.Italic = $true; $d.Range('B3').Font.Underline = 2; $d.Range('B4').Font.Strikethrough = $true; $d.Range('B5').Font.Size = 16; $d.Range('B5').Font.Name = 'Georgia'; $d.Range('B6').Font.Color = 0x0000FF
    $d.Range('C2').Interior.Color = 0x00FFFF; $d.Range('C3').Interior.Pattern = 17; $d.Range('C3').Interior.PatternColor = 0x0000FF; $d.Range('C4').Borders.Item(9).LineStyle = -4115; $d.Range('C5').Borders.Item(9).LineStyle = -4119; $d.Range('C6').VerticalAlignment = -4160; $d.Range('C7').Orientation = 45
    $d.Range('D10').WrapText = $true; $d.Range('B7').IndentLevel = 2; $d.Range('B7').HorizontalAlignment = -4131
    $t = $d.Range('A12'); $t.Value2 = 'plain red bold'; $t.Characters(7, 3).Font.Color = 255; $t.Characters(11, 4).Font.Bold = $true
    $d.Range('D2:D3').Locked = $false; $d.Range('F2').FormulaHidden = $true
  }
  Step 'layout' {
    $d.Columns.Item(1).ColumnWidth = 18; $d.Columns.Item(3).ColumnWidth = 25.5; $d.Columns.Item(8).Hidden = $true; $d.Rows.Item(1).RowHeight = 30; $d.Rows.Item(13).Hidden = $true
    $d.Range('A14:C15').Merge(); $d.Range('A14').Value2 = 'merged'; $d.Range('E14:E15').Merge()
    [void]$d.Activate(); $xl.ActiveWindow.FreezePanes = $false; $xl.ActiveWindow.SplitColumn = 1; $xl.ActiveWindow.SplitRow = 1; $xl.ActiveWindow.FreezePanes = $true; $xl.ActiveWindow.Zoom = 110
    [void]$d.Rows('17:19').Group()
  }
  Step 'links and notes' {
    [void]$d.Hyperlinks.Add($d.Range('A16'), 'https://example.com/a?b=1', '', 'Tip', 'Web link'); [void]$d.Hyperlinks.Add($d.Range('B16'), '', "'Calc sheet'!B2", '', 'Inner link')
    [void]$d.Range('D16').AddComment("A note`nwith two lines")
  }
  Step 'filter' { [void]$d.Range('A1:F7').AutoFilter(2, @('North', 'West'), 7) }
  Step 'validation' { [void]$d.Range('B20').Validation.Add(3, 1, 1, 'Yes,No'); $v = $d.Range('C20:C22').Validation; [void]$v.Add(1, 2, 1, '1', '=$D$2*10'); $v.ErrorTitle = 'Oops'; $v.ErrorMessage = 'Between 1 and 50'; $v.InputTitle = 'Hint'; $v.InputMessage = 'A whole number' }
  Step 'conditional formats' {
    $c = $d.Range('D2:D7').FormatConditions.Add(1, 5, '=5'); $c.Font.Bold = $true; $c.Interior.Color = 0x00FF00
    $c = $d.Range('B2:B7').FormatConditions.Add(2, $none, '=$D2<0'); $c.Font.Color = 0x0000FF
    [void]$d.Range('E2:E7').FormatConditions.AddColorScale(3); [void]$d.Range('F2:F7').FormatConditions.AddDatabar()
  }
  $m = $wb.Worksheets.Add($none, $d); $m.Name = 'Calc sheet'
  $h = $wb.Worksheets.Add($none, $m); $h.Name = 'Hidden'; $h.Range('D2').Value2 = 11; $h.Range('A1').Value2 = 'hidden sheet'; $h.Tab.Color = 0x00C0FF
  [void]$wb.Names.Add('Quantities', '=Data!$D$2:$D$7'); [void]$wb.Names.Add('Rate', '=0.19'); [void]$m.Names.Add('Local', "='Calc sheet'!`$B`$2"); [void]$wb.Names.Add('Next', "=Data!`$D2")
  $formulas = @('=SUM(Quantities)', '=B1*2+Rate', '=SUM(Data!D2:D7,Data!E2:E3)', '=IF(B1>10,"big ""x""",IF(B1=0,"zero",-B1))', '=Data!$A2+Data!A$2', '=SUM(Data!D:D)', '=SUM(Data!2:3)', '=(1+2)*3^2%-(-4)', '=A1&" "&"b"', '=SUM({1,2;3,4}*2)',
    '=INDEX(Data!A1:F7,3,4)', '=VLOOKUP("Pear",Data!C2:E7,3,FALSE)', '=COUNTIF(Data!B2:B7,"North")', '=SUMPRODUCT(Data!D2:D7,Data!E2:E7)', '=CHOOSE(2,"a","b","c")', '=ROUND(PI(),4)', '=TEXT(Data!A2,"yyyy-mm-dd")', '=MAX(,3)', '=ISERROR(Data!C9)', '=SUM(Data!D2:D7 Data!D3:E4)', '=SUM((Data!D2:D3,Data!D5))', '=SUM(Data:Hidden!D2)', '=#REF!+1', '=OFFSET(Data!A1,1,3)', '=INDIRECT("Data!D3")', '=Local+1', '=A1=B1', '=A1<>B1', '=SUMIFS(Data!D2:D7,Data!B2:B7,"North",Data!C2:C7,"Pear")', '=IFERROR(1/0,"none")', '=AVERAGEIF(Data!D2:D7,">4")', '=TRUE', '=NOT(FALSE)', '=1.5E+20', '=DATE(2024,2,29)', '=MATCH("Fig",Data!C1:C7,0)', '=LEFT("abc",2)&MID("abc",2,1)', '=SUBTOTAL(9,Data!D2:D7)', '=RAND()*0', '=NPV(0.1,Data!D2:D7)', '=STDEV.S(Data!D2:D7)', '=XLOOKUP("Fig",Data!C2:C7,Data!D2:D7)', '=CONCAT("a","b")', '=IFS(B1>1,"yes",TRUE,"no")')
  $n = 0
  foreach ($f in $formulas) { $n++; try { $m.Cells.Item($n, 1).Value2 = "f$n"; $m.Cells.Item($n, 2).Formula = $f } catch { "FAIL formula $f" } }
  Step 'array formulas' { $m.Range('D1:D3').FormulaArray = '=Data!D2:D4*2'; $m.Range('E1').FormulaArray = '=SUM(Data!D2:D7*Data!E2:E7)' }
  Step 'filled formulas' { $m.Range('G1:G40').Formula = '=ROW()*2'; $m.Range('H1:H40').Formula = '=G1+$G$1+H$41' }
  $w = $wb.Worksheets.Add($none, $h); $w.Name = 'Very'; $w.Range('A1').Value2 = 'very hidden'
  Step 'page setup' { $d.PageSetup.Orientation = 2; $d.PageSetup.LeftMargin = 36; $d.PageSetup.PrintArea = '$A$1:$F$16'; $d.PageSetup.PrintTitleRows = '$1:$1'; $d.PageSetup.CenterHeader = 'Report &P' }
  $h.Visible = 0; $w.Visible = 2; [void]$d.Activate(); $xl.Calculate()
  Step 'xlsx' { Save $wb 'book.xlsx' 51 }
  Step 'xlsb' { Save $wb 'book.xlsb' 50 }
  Step 'xlsx password' { Save $wb 'encrypted.xlsx' 51 'test-pass' }
  Step 'xlsb password' { Save $wb 'encrypted.xlsb' 50 'test-pass' }
  Step 'password to modify' { Save $wb 'modify.xlsx' 51 '' 'mod-pass' $true }
  $wb.Password = ''; $wb.WritePassword = ''
  Step 'ods' { Save $wb 'book.ods' 60 '' '' $false }
  Step 'xls' { Save $wb 'book.xls' 56 '' '' $false }
  Step 'xls password' { Save $wb 'encrypted.xls' 56 'test-pass' }
  Step 'excel 5 file' { Save $wb 'book95.xls' 39 '' }
  $wb.Close($false)

  Step 'protected' {
    $p = $xl.Workbooks.Add(); while ($p.Worksheets.Count -lt 3) { [void]$p.Worksheets.Add($none, $p.Worksheets.Item($p.Worksheets.Count)) }
    $s = $p.Worksheets.Item(1); $s.Name = 'Password'; $s.Range('A1:C3').Value2 = 7; $s.Range('A1').Locked = $false; $s.Range('C1').Formula = '=A1*2'; $s.Range('C1').FormulaHidden = $true
    [void]$s.Protection.AllowEditRanges.Add('Open', $s.Range('B1:B3')); [void]$s.Protection.AllowEditRanges.Add('Secret', $s.Range('C2:C3'), 'test-pass')
    $s.Protect('test-pass', $true, $true, $true, $false, $true, $false, $false, $false, $true, $false, $false, $false, $true, $true, $false)
    $s = $p.Worksheets.Item(2); $s.Name = 'Plain'; $s.Range('A1').Value2 = 1; $s.Protect()
    $s = $p.Worksheets.Item(3); $s.Name = 'Open'; $s.Range('A1').Value2 = 1
    $p.Protect('test-pass', $true, $false)
    Save $p 'protected.xlsx' 51; Save $p 'protected.xlsb' 50; Save $p 'protected.xls' 56
    $p.Close($false)
  }
  Step '1904 dates' {
    $p = $xl.Workbooks.Add(); $p.Date1904 = $true; $p.Worksheets.Item(1).Range('A1').Value = [datetime]'2024-02-29'
    Save $p 'mac.xlsx' 51; Save $p 'mac.xlsb' 50; Save $p 'mac.xls' 56; Save $p 'mac.ods' 60
    $p.Close($false)
  }
  Step 'older encryption' {
    $p = $xl.Workbooks.Add(); $p.Worksheets.Item(1).Range('A1').Value2 = 'secret'; $p.RemovePersonalInformation = $true
    Save $p 'agile-small.xlsx' 51 'test-pass'
    $p.SetPasswordEncryptionOptions('Microsoft Enhanced RSA and AES Cryptographic Provider', 'AES 128', 128, $true); Save $p 'standard.xlsx' 51 'test-pass'
    $p.SetPasswordEncryptionOptions('Microsoft Enhanced Cryptographic Provider v1.0', 'RC4', 128, $true); Save $p 'rc4-capi.xls' 56 'test-pass'
    $p.Close($false)
  }
  foreach ($f in 'book.xlsx', 'book.xlsb', 'book.xls', 'book.ods', 'mac.xls', 'mac.xlsb', 'mac.ods') { if (Test-Path (Join-Path $out $f)) { Step "read $f" { Dump $f } } }
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
