# Asks the installed Microsoft Excel what formulas are and what they give. Windows only; own hidden instance.
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel/oracle.ps1 ask.txt answers.txt
# ask.txt, UTF-8, one line each, fields separated by tabs:
#   set   Sheet!A1   value or =formula       puts something in a cell (JSON for values: 1, "text", true); sheets are made as needed
#   name  Name       =Sheet!$A$1:$A$4        defines a name
#   table Sheet!A1:C4  Name                  makes a table
#   old   Sheet!C2   =A1:A4                  as before dynamic arrays (Range.Formula: implicit intersection)
#   new   Sheet!C2   =A1:A4                  as typed today (Range.Formula2)
#   cse   Sheet!C2   =A1:A4                  Ctrl+Shift+Enter (Range.FormulaArray)
# answers.txt has one JSON line per old/new/cse line, in order: {"f2": what Excel shows, "f": Range.Formula, "v": result}.
# A result that spills is a list of rows; an error is {"e":"#N/A"}; a formula Excel refuses gives {"bad":true}.
#   save  C:\folder\file.xlsx                saves what is there so far (.xlsx, .xlsb, .xls or .ods by its extension)
#   keep                                     from here on the cells of old/new/cse lines keep their formulas
#   read  C:\folder\file.xlsx                opens a file, calculates everything anew, and gives one line per formula:
#                                            (a third field: saves it there, as Excel writes it)
#                                            {"at": "Sheet!C2", "f2", "f", "v", "kind": "" | "array" | "dynamic"}
# The cell is emptied again after each question (unless "keep").
param([Parameter(Mandatory = $true)][string]$Ask, [Parameter(Mandatory = $true)][string]$Answers)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
Add-Type -TypeDefinition @'
using System; using System.Text; using System.Globalization;
public static class J {
  static readonly string[] Names = new string[60];
  static J() { Names[0]="#NULL!"; Names[7]="#DIV/0!"; Names[15]="#VALUE!"; Names[23]="#REF!"; Names[29]="#NAME?"; Names[36]="#NUM!"; Names[42]="#N/A"; Names[43]="#GETTING_DATA"; Names[45]="#SPILL!"; Names[46]="#CONNECT!"; Names[47]="#BLOCKED!"; Names[48]="#UNKNOWN!"; Names[49]="#FIELD!"; Names[50]="#CALC!"; }
  public static string S(string s) {
    var b = new StringBuilder("\"");
    foreach (char c in s) { if (c == '"' || c == '\\') b.Append('\\').Append(c); else if (c < 32 || c > 126) b.Append("\\u").Append(((int)c).ToString("x4")); else b.Append(c); }
    return b.Append('"').ToString();
  }
  public static string V(object v) {
    if (v == null) return "null";
    if (v is int) { int c = (int)v + 2146826288; return "{\"e\":" + S(c >= 0 && c < 60 && Names[c] != null ? Names[c] : "?" + c) + "}"; }
    if (v is bool) return (bool)v ? "true" : "false";
    if (v is double) return ((double)v).ToString("R", CultureInfo.InvariantCulture);
    var a = v as Array;
    if (a != null) {
      var b = new StringBuilder("[");
      for (int r = a.GetLowerBound(0); r <= a.GetUpperBound(0); r++) { if (r > a.GetLowerBound(0)) b.Append(','); b.Append('['); for (int c = a.GetLowerBound(1); c <= a.GetUpperBound(1); c++) { if (c > a.GetLowerBound(1)) b.Append(','); b.Append(V(a.GetValue(r, c))); } b.Append(']'); }
      return b.Append(']').ToString();
    }
    return S(Convert.ToString(v, CultureInfo.InvariantCulture));
  }
}
'@
$lines = [IO.File]::ReadAllLines($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Ask), [Text.Encoding]::UTF8)
$to = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Answers)
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
[IO.File]::WriteAllText("$to.pid", "$xlPid") # for whoever has to stop a calculation that never ends
$out = New-Object IO.StreamWriter($to, $false, (New-Object Text.UTF8Encoding $false)); $out.AutoFlush = $true; $count = 0; $keep = $false
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.ScreenUpdating = $false; $xl.AskToUpdateLinks = $false
  $wb = $xl.Workbooks.Add(); $sheets = @{}
  while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item(2).Delete() }
  $wb.Worksheets.Item(1).Name = 'Ask'; $sheets['Ask'] = $wb.Worksheets.Item(1)
  # (Assigning Value2 with changing types trips PowerShell's call cache.)
  function Put($cell, $value) { [void][System.__ComObject].InvokeMember('Value2', 'SetProperty', $null, $cell, [object[]]@(, $value)) }
  function Cell([string]$at) {
    $p = $at.Split('!')
    if (-not $sheets.ContainsKey($p[0])) { $s = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $s.Name = $p[0]; $sheets[$p[0]] = $s }
    , $sheets[$p[0]].Range($p[1])   # (the comma: PowerShell would take a range apart into cells)
  }
  foreach ($line in $lines) {
    if (-not $line -or $line[0] -eq '#') { continue }
    $x = $line.Split("`t")
    switch ($x[0]) {
      'set' {
        $c = Cell $x[1]; $t = $x[2]
        if ($t[0] -eq '=') { $c.Formula2 = $t }
        elseif ($t[0] -eq '"') { $c.NumberFormat = '@'; Put $c ([string][regex]::Unescape($t.Substring(1, $t.Length - 2))); $c.NumberFormat = 'General' }
        elseif ($t -eq 'true' -or $t -eq 'false') { Put $c ([bool]($t -eq 'true')) }
        else { Put $c ([double]::Parse($t, [Globalization.CultureInfo]::InvariantCulture)) }
      }
      'name' { [void]$wb.Names.Add($x[1], $x[2]) }
      'table' { $c = Cell $x[1]; $o = $c.Worksheet.ListObjects.Add(1, $c, [Type]::Missing, 1); $o.Name = $x[2] }
      'keep' { $keep = $true }
      'save' { Remove-Item $x[1] -Force -ErrorAction SilentlyContinue; $wb.SaveAs($x[1], $(switch ([IO.Path]::GetExtension($x[1])) { '.xls' { 56 } '.xlsb' { 50 } '.ods' { 60 } default { 51 } })) }
      'read' {
        $file = $xl.Workbooks.Open($x[1], 0, $true)
        $xl.CalculateFullRebuild()
        foreach ($s in $file.Worksheets) {
          $all = $null; try { $all = $s.UsedRange.SpecialCells(-4123) } catch { }
          if ($all) { foreach ($c in $all.Cells) {
            $kind = if ($c.HasSpill -and $c.SpillParent.Address() -eq $c.Address()) { 'dynamic' } elseif ($c.HasArray) { 'array' } else { '' }
            $out.WriteLine('{"at":' + [J]::S($s.Name + '!' + $c.Address($false, $false)) + ',"f2":' + [J]::S($c.Formula2) + ',"f":' + [J]::S($c.Formula) + ',"v":' + [J]::V($c.Value2) + ',"kind":"' + $kind + '"}'); $count++
          } }
        }
        if ($x.Count -gt 2) { Remove-Item $x[2] -Force -ErrorAction SilentlyContinue; $file.SaveCopyAs($x[2]) }
        $file.Close($false)
      }
      default {
        $c = Cell $x[1]
        try {
          if ($x[0] -eq 'old') { $c.Formula = $x[2] } elseif ($x[0] -eq 'new') { $c.Formula2 = $x[2] } else { $c.FormulaArray = $x[2] }
          $v = if ($c.HasSpill) { ,$c.SpillingToRange.Value2 } else { $c.Value2 }
          $out.WriteLine('{"f2":' + [J]::S($c.Formula2) + ',"f":' + [J]::S($c.Formula) + ',"v":' + [J]::V($v) + '}')
        } catch { $out.WriteLine('{"bad":true}') }
        $count++
        if (-not $keep) { try { [void]$c.ClearContents() } catch { } }
      }
    }
  }
  $out.Close()
  "$count answers"
  $wb.Close($false)
} catch { "FAILED at: $line"; $_.ScriptStackTrace; throw } finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 300
  # Only the instance started here, never one the user has open.
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
  Remove-Item "$to.pid" -Force -ErrorAction SilentlyContinue
}
