# Checks with the installed Microsoft Excel that the passwords in a workbook Mythra Ledger wrote work there:
# the right one opens the file or removes the protection, a wrong one does not. Windows only. Own hidden instance.
#   powershell -NoProfile -File scripts/excel/check-passwords.ps1 file.xlsx [-Open pw] [-Sheets pw] [-Structure pw] [-Modify pw] [-Range pw]
param([Parameter(Mandatory = $true)][string]$File, [string]$Open, [string]$Sheets, [string]$Structure, [string]$Modify, [string]$Range)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$path = (Resolve-Path $File).ProviderPath
$none = [Type]::Missing
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$script:bad = 0
function Say($ok, $text) { if ($ok) { "ok   $text" } else { $script:bad++; "FAIL $text" } }
function Refused([scriptblock]$do) { try { & $do; $false } catch { $true } }
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AskToUpdateLinks = $false; $xl.EnableEvents = $false
  if ($Open) { Say (Refused { $w = $xl.Workbooks.Open($path, 0, $true, $none, 'not-' + $Open); $w.Close($false) }) 'a wrong password does not open it' }
  if ($Modify) { Say (Refused { $w = $xl.Workbooks.Open($path, 0, $false, $none, $(if ($Open) { $Open } else { $none }), 'not-' + $Modify); $w.Close($false) }) 'a wrong password gives no write access' }
  $wb = $xl.Workbooks.Open($path, 0, (-not $Modify), $none, $(if ($Open) { $Open } else { $none }), $(if ($Modify) { $Modify } else { $none }), $true)
  Say ($wb.Worksheets.Count -gt 0) "opened: $($wb.Worksheets.Count) sheets, A1 = $($wb.Worksheets.Item(1).Range('A1').Text), read-only recommended = $($wb.ReadOnlyRecommended), encryption = $($wb.PasswordEncryptionAlgorithm) $($wb.PasswordEncryptionKeyLength)"
  if ($Modify) { Say (-not $wb.ReadOnly) 'the password gives write access' }
  foreach ($s in $wb.Worksheets) {
    if (-not $s.ProtectContents) { continue }
    $p = $s.Protection
    "     $($s.Name): format cells $($p.AllowFormattingCells), insert rows $($p.AllowInsertingRows), sort $($p.AllowSorting), filter $($p.AllowFiltering), objects $($s.ProtectDrawingObjects), scenarios $($s.ProtectScenarios), ranges $($p.AllowEditRanges.Count)"
    if ($Range) { foreach ($r in $p.AllowEditRanges) { if ($r.Range.Cells.Count) { try { $r.Unprotect('not-' + $Range) } catch {}; try { $r.Unprotect($Range); "ok   range $($r.Title) opens" } catch { $script:bad++; "FAIL range $($r.Title): $($_.Exception.Message)" } } } }
    if ($Sheets) { [void](Refused { $s.Unprotect('not-' + $Sheets) }); Say $s.ProtectContents "$($s.Name): a wrong password leaves it protected" }
    [void](Refused { if ($Sheets) { $s.Unprotect($Sheets) } else { $s.Unprotect() } }); Say (-not $s.ProtectContents) "$($s.Name): unprotected"
  }
  if ($wb.ProtectStructure) {
    if ($Structure) { [void](Refused { $wb.Unprotect('not-' + $Structure) }); Say $wb.ProtectStructure 'a wrong password leaves the structure protected' }
    [void](Refused { if ($Structure) { $wb.Unprotect($Structure) } else { $wb.Unprotect() } }); Say (-not $wb.ProtectStructure) 'structure unprotected'
  }
  $wb.Close($false)
  if ($script:bad) { "$($script:bad) problem(s)" } else { 'no problems' }
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
