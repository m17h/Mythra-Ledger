# Writes workbooks with links to other workbooks, connections, query tables, Power Query and the web
# functions, as the installed Excel makes them (own hidden instance). Windows only.
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel/make-data.ps1 outFolder [http://127.0.0.1:port]
# outFolder gets source.xlsx, sub\other.xlsx, data.csv, links.xlsx, queries.xlsx, web.xlsx and values.json.
# The address is a local test server that serves /text, /pic.png and /table.html (see serve-data.mjs).
param([Parameter(Mandatory = $true)][string]$Out, [string]$Web = '')
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
New-Item -ItemType Directory -Force $Out | Out-Null
$Out = (Resolve-Path -LiteralPath $Out).Path
New-Item -ItemType Directory -Force "$Out\sub" | Out-Null
Get-ChildItem $Out -Filter '*.xlsx' -Recurse | Remove-Item -Force -Confirm:$false
[IO.File]::WriteAllText("$Out\data.csv", "Region,Amount,Date`r`nNorth,10.5,2024-01-05`r`nSouth,20,2024-02-06`r`n North ,5,2024-03-07`r`nWest,,2024-04-08`r`n")
$steps = New-Object Collections.Generic.List[string]
function Step($name, [scriptblock]$do) { try { & $do; $steps.Add("$name ok") } catch { $steps.Add("$name FAILED: $($_.Exception.Message)") } }
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $xl.EnableEvents = $false; $xl.AskToUpdateLinks = $false
  $src = $xl.Workbooks.Add(); $s = $src.Worksheets.Item(1); $s.Name = 'Sheet1'
  $rows = @(@('Item', 'Price', 'Stock'), @('Apple', 1.5, 10), @('Pear', 2.25, 0), @('Fig', 4, 7))
  $grid = New-Object 'object[,]' 4, 3
  for ($i = 0; $i -lt 4; $i++) { for ($j = 0; $j -lt 3; $j++) { $grid[$i, $j] = $rows[$i][$j] } }
  $s.Range('A1:C4').Value2 = $grid
  $s.Range('D1').Formula = 'TRUE'; $s.Range('D2').Formula = '=1/0'; $s.Range('D3').Value2 = "it's <b> & ""q"""
  $w = $src.Worksheets.Add([Type]::Missing, $s); $w.Name = 'My Data'; $w.Range('A1').Formula = '42'; $w.Range('B2').Value2 = 'two'
  [void]$src.Names.Add('Rate', '=Sheet1!$B$2'); [void]$src.Names.Add('Prices', '=Sheet1!$B$2:$B$4'); [void]$src.Names.Add('Tax', '=0.2')
  [void]$w.Names.Add('Local', "='My Data'!`$A`$1")
  $src.SaveAs("$Out\source.xlsx", 51)
  $oth = $xl.Workbooks.Add(); $oth.Worksheets.Item(1).Name = 'Data'; $oth.Worksheets.Item(1).Range('A1').Formula = '7'; $oth.SaveAs("$Out\sub\other.xlsx", 51)
  $b = $xl.Workbooks.Add(); $t = $b.Worksheets.Item(1); $t.Name = 'Links'
  $f = @('=[source.xlsx]Sheet1!B2', '=SUM([source.xlsx]Sheet1!$B$2:$B$4)', '=VLOOKUP("Pear",[source.xlsx]Sheet1!A:C,2,FALSE)', "='[source.xlsx]My Data'!A1", '=source.xlsx!Rate*2',
    '=SUM(source.xlsx!Prices)', "='[source.xlsx]My Data'!Local", '=[source.xlsx]Sheet1!D2', '=[source.xlsx]Sheet1!D3', '=[source.xlsx]Sheet1!E9', '=[other.xlsx]Data!A1+[source.xlsx]Sheet1!D1',
    '=INDEX([source.xlsx]Sheet1!A2:C4,3,1)', '=source.xlsx!Tax', '=SUM([source.xlsx]Sheet1!B:B)', '=SUMPRODUCT([source.xlsx]Sheet1!B2:B4,[source.xlsx]Sheet1!C2:C4)', '=INDIRECT("[source.xlsx]Sheet1!B2")', "=SUM('[source.xlsx]Sheet1:My Data'!A1)", '=SUMIF([source.xlsx]Sheet1!A2:A4,"Fig",[source.xlsx]Sheet1!B2:B4)')
  for ($i = 0; $i -lt $f.Count; $i++) { $n = $i; Step "link $($f[$n])" { $t.Cells.Item($n + 1, 1).Formula2 = $f[$n] } }
  Step 'link spill' { $t.Range('C1').Formula2 = '=[source.xlsx]Sheet1!A1:C4' }
  Step 'link name' { [void]$b.Names.Add('FarRate', '=[source.xlsx]Sheet1!$B$3') ; $t.Range('B1').Formula2 = '=FarRate' }
  $b.SaveAs("$Out\links.xlsx", 51)
  $src.Close($false); $oth.Close($false)
  $xl.CalculateFull()
  $vals = [ordered]@{}
  for ($i = 1; $i -le $f.Count; $i++) { $vals["A$i"] = @($t.Cells.Item($i, 1).Formula2, $t.Cells.Item($i, 1).Text) }
  $vals['sources'] = @($b.LinkSources(1))
  $b.Save(); $b.Close($false)

  # Power Query, a text connection and a query table
  $q = $xl.Workbooks.Add(); $qs = $q.Worksheets.Item(1); $qs.Name = 'Loaded'
  $m = @"
let
    Source = Csv.Document(File.Contents("$Out\data.csv"),[Delimiter=",", Columns=3, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Region", type text}, {"Amount", type number}, {"Date", type date}}),
    #"Trimmed Text" = Table.TransformColumns(#"Changed Type",{{"Region", Text.Trim, type text}}),
    #"Filtered Rows" = Table.SelectRows(#"Trimmed Text", each [Amount] <> null and [Amount] > 4),
    #"Sorted Rows" = Table.Sort(#"Filtered Rows",{{"Amount", Order.Descending}})
in
    #"Sorted Rows"
"@
  Step 'query add' { [void]$q.Queries.Add('Sales', $m, 'Sales from a text file') }
  Step 'query second' { [void]$q.Queries.Add('Totals', "let`r`n    Source = Sales,`r`n    #""Grouped Rows"" = Table.Group(Source, {""Region""}, {{""Total"", each List.Sum([Amount]), type nullable number}, {""Count"", each Table.RowCount(_), Int64.Type}})`r`nin`r`n    #""Grouped Rows""") }
  Step 'query load' {
    $lo = $qs.ListObjects.Add(0, 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Sales;Extended Properties=""', $true, 1, $qs.Range('A1'))
    $lo.QueryTable.CommandType = 2; $lo.QueryTable.CommandText = @('SELECT * FROM [Sales]'); $lo.Name = 'Sales'
    [void]$lo.QueryTable.Refresh($false)
    $script:loaded = $lo.Range.Address($false, $false)
  }
  $vals['loaded'] = $script:loaded
  Step 'text table' {
    $ts = $q.Worksheets.Add([Type]::Missing, $qs); $ts.Name = 'Text'
    $qt = $ts.QueryTables.Add("TEXT;$Out\data.csv", $ts.Range('B2')); $qt.TextFileCommaDelimiter = $true; $qt.TextFileParseType = 1; $qt.Name = 'data'; [void]$qt.Refresh($false)
  }
  if ($Web) {
    Step 'web table' {
      $ws2 = $q.Worksheets.Add([Type]::Missing, $q.Worksheets.Item($q.Worksheets.Count)); $ws2.Name = 'Web'
      $qt = $ws2.QueryTables.Add("URL;$Web/table.html", $ws2.Range('A1')); $qt.WebSelectionType = 3; $qt.WebTables = '1'; $qt.Name = 'web'; [void]$qt.Refresh($false)
    }
  }
  $vals['connections'] = @(foreach ($c in $q.Connections) { "$($c.Name)|$($c.Type)|$($c.Description)" })
  $q.SaveAs("$Out\queries.xlsx", 51); $q.Close($false)

  $x = $xl.Workbooks.Add(); $p = $x.Worksheets.Item(1); $p.Name = 'Web'
  $p.Range('A1').Formula2 = '=ENCODEURL("a b/ü&c")'; $p.Range('A2').Formula2 = '=FILTERXML("<r><i n=""1"">x</i><i>y</i></r>","//i")'
  if ($Web) {
    Step 'webservice' { $p.Range('B1').Formula2 = "=WEBSERVICE(""$Web/text"")"; $vals['webservice'] = $p.Range('B1').Text }
    $n = 1
    foreach ($a in @('', ',"Alt text"', ',"Fill",1', ',"Original",2', ',"Custom",3,40,60')) { $k = $n; $arg = $a; Step "image$arg" { $p.Range("D$k").Formula2 = "=IMAGE(""$Web/pic.png""$arg)" }; $n++ }
    Step 'image wait' { $xl.CalculateUntilAsyncQueriesDone(); for ($i = 0; $i -lt 20 -and $p.Range('D1').Text -match 'BUSY'; $i++) { Start-Sleep -Milliseconds 300 }; $vals['image'] = @(1..5 | ForEach-Object { $p.Range("D$_").Text }) }
  }
  $x.SaveAs("$Out\web.xlsx", 51); $x.Close($false)
  $vals['steps'] = $steps
  [IO.File]::WriteAllText("$Out\values.json", ($vals | ConvertTo-Json -Depth 5))
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
