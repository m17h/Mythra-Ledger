# Creates a workbook of varied drawing objects with the installed Microsoft Excel (preset shapes,
# adjusted, rotated and flipped ones, gradients, groups with pictures, glued connectors, rich and
# linked text, WordArt, form controls, checkboxes in cells, threaded comments, notes), to test
# reading, editing and saving them. Windows only. Own hidden instance.
#   powershell -NoProfile -File scripts/excel/make-shapes.ps1 out.xlsx
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
Add-Type -AssemblyName System.Drawing
$path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out)
$png = [IO.Path]::Combine([IO.Path]::GetDirectoryName($path), 'make-shapes-picture.png')
$bmp = New-Object System.Drawing.Bitmap 120, 80
$g = [System.Drawing.Graphics]::FromImage($bmp); $g.Clear([System.Drawing.Color]::SteelBlue)
$g.FillEllipse([System.Drawing.Brushes]::Gold, 10, 10, 60, 60); $g.FillRectangle([System.Drawing.Brushes]::White, 80, 5, 30, 20); $g.Dispose()
$bmp.Save($png, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
function Step($name, [scriptblock]$do) { try { & $do; "ok   $name" } catch { "FAIL $name : $($_.Exception.Message)" } }
function Rgb($r, $g, $b) { $r + 256 * $g + 65536 * $b }
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Add()
  $s = $wb.Worksheets.Item(1); $s.Name = 'Shapes'
  $s.Range('A1').Value2 = 'Text from a cell'
  Step 'many presets' {
    # MsoAutoShapeType: every kind that AddShape takes
    $n = 0
    foreach ($t in 1..137 + 139..183) {
      try {
        $x = 10 + ($n % 14) * 66; $y = 30 + [Math]::Floor($n / 14) * 54
        $h = $s.Shapes.AddShape($t, $x, $y, 54, 42); $h.Name = "Preset $t"; $n++
      } catch {}
    }
    "     $n presets"
  }
  $t = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $t.Name = 'Looks'
  Step 'adjusted' {
    $h = $t.Shapes.AddShape(5, 20, 20, 120, 60); $h.Name = 'Adjusted'; $h.Adjustments.Item(1) = 0.4
    $h = $t.Shapes.AddShape(33, 160, 20, 120, 60); $h.Name = 'Arrow'; $h.Adjustments.Item(1) = 0.3; $h.Adjustments.Item(2) = 0.8
  }
  Step 'rotated and flipped' {
    $h = $t.Shapes.AddShape(33, 300, 20, 120, 40); $h.Name = 'Rot30'; $h.Rotation = 30
    $h = $t.Shapes.AddShape(33, 440, 40, 120, 40); $h.Name = 'Rot90'; $h.Rotation = 90
    $h = $t.Shapes.AddShape(33, 560, 40, 120, 40); $h.Name = 'Rot300'; $h.Rotation = 300
    $h = $t.Shapes.AddShape(8, 680, 20, 80, 60); $h.Name = 'FlipH'; $h.Flip(0); $h.TextFrame2.TextRange.Text = 'Flip'
    $h = $t.Shapes.AddShape(8, 780, 20, 80, 60); $h.Name = 'FlipV'; $h.Flip(1); $h.TextFrame2.TextRange.Text = 'Flip'
  }
  Step 'fills' {
    $h = $t.Shapes.AddShape(1, 20, 110, 100, 60); $h.Name = 'Linear'; $h.Fill.TwoColorGradient(1, 1); $h.Fill.ForeColor.RGB = Rgb 255 0 0; $h.Fill.BackColor.RGB = Rgb 255 255 0; $h.Fill.GradientAngle = 45
    $h = $t.Shapes.AddShape(9, 130, 110, 100, 60); $h.Name = 'Radial'; $h.Fill.TwoColorGradient(7, 1)
    $h = $t.Shapes.AddShape(1, 240, 110, 100, 60); $h.Name = 'Clear'; $h.Fill.ForeColor.RGB = Rgb 0 128 0; $h.Fill.Transparency = 0.5
    $h = $t.Shapes.AddShape(1, 350, 110, 100, 60); $h.Name = 'Pattern'; $h.Fill.Patterned(22); $h.Fill.ForeColor.RGB = Rgb 0 0 160; $h.Fill.BackColor.RGB = Rgb 220 220 255
    $h = $t.Shapes.AddShape(1, 460, 110, 100, 60); $h.Name = 'PictureFill'; $h.Fill.UserPicture($png)
    $h = $t.Shapes.AddShape(1, 570, 110, 100, 60); $h.Name = 'NoFill'; $h.Fill.Visible = 0; $h.Line.Weight = 3; $h.Line.DashStyle = 4; $h.Line.ForeColor.ObjectThemeColor = 6
    $h = $t.Shapes.AddShape(1, 680, 110, 100, 60); $h.Name = 'Shadow'; $h.Fill.ForeColor.ObjectThemeColor = 7; $h.Fill.ForeColor.Brightness = 0.4; $h.Shadow.Type = 21; $h.Line.Visible = 0
    $h = $t.Shapes.AddShape(1, 790, 110, 100, 60); $h.Name = 'ThreeD'; $h.ThreeD.BevelTopType = 3; $h.Glow.Radius = 8; $h.Glow.Color.RGB = Rgb 255 128 0
  }
  Step 'text' {
    $h = $t.Shapes.AddTextbox(1, 20, 190, 200, 90); $h.Name = 'Rich'
    $r = $h.TextFrame2.TextRange; $r.Text = "First paragraph`rSecond centred`rThird right"
    $r.Paragraphs(1).Characters(1, 5).Font.Bold = -1; $r.Paragraphs(1).Characters(7, 9).Font.Fill.ForeColor.RGB = Rgb 200 0 0
    $r.Paragraphs(2).ParagraphFormat.Alignment = 2; $r.Paragraphs(2).Font.Size = 16; $r.Paragraphs(2).Font.Italic = -1; $r.Paragraphs(2).Font.Name = 'Georgia'
    $r.Paragraphs(3).ParagraphFormat.Alignment = 3; $r.Paragraphs(3).Font.UnderlineStyle = 2
    $h = $t.Shapes.AddShape(1, 240, 190, 120, 60); $h.Name = 'Plain text'; $h.TextFrame2.TextRange.Text = 'Default size'
    $h = $t.Shapes.AddShape(5, 380, 190, 120, 60); $h.Name = 'Anchored'; $h.TextFrame2.TextRange.Text = 'Bottom, tight'; $h.TextFrame2.VerticalAnchor = 4; $h.TextFrame2.MarginLeft = 2; $h.TextFrame2.MarginBottom = 1; $h.TextFrame2.WordWrap = 0
    $h = $t.Shapes.AddTextbox(1, 520, 190, 100, 20); $h.Name = 'Autofit'; $h.TextFrame2.TextRange.Text = 'This box grows with its text, line after line'; $h.TextFrame2.AutoSize = 1
    $h = $t.Shapes.AddShape(1, 640, 190, 120, 40); $h.Name = 'Linked'; $h.OLEFormat.Object.Formula = '=Shapes!$A$1'
    $h = $t.Shapes.AddShape(1, 780, 190, 60, 90); $h.Name = 'Vertical'; $h.TextFrame2.TextRange.Text = 'Turned'; $h.TextFrame2.Orientation = 2
    $h = $t.Shapes.AddTextEffect(0, 'WordArt here', 'Arial Black', 28, 0, 0, 20, 300); $h.Name = 'WordArt'
    $h = $t.Shapes.AddTextEffect(22, 'Waves', 'Impact', 32, 0, 0, 260, 300); $h.Name = 'WordArt wave'; $h.TextFrame2.WarpFormat = 20
  }
  Step 'links, alt text, placement' {
    $h = $t.Shapes.AddShape(1, 420, 300, 100, 40); $h.Name = 'Web link'; [void]$t.Hyperlinks.Add($h, 'https://example.com/page', '', 'Go there'); $h.AlternativeText = 'A box with a link'; $h.Title = 'Box'
    $h = $t.Shapes.AddShape(1, 540, 300, 100, 40); $h.Name = 'Place link'; [void]$t.Hyperlinks.Add($h, '', 'Shapes!A1'); $h.Placement = 2
    $h = $t.Shapes.AddShape(1, 660, 300, 60, 40); $h.Name = 'Free'; $h.Placement = 3
    $h = $t.Shapes.AddShape(1, 740, 300, 60, 40); $h.Name = 'Hidden one'; $h.Visible = 0
    $h = $t.Shapes.AddShape(1, 820, 300, 60, 40); $h.Name = 'Unlocked'; $h.Locked = $false; $h.OnAction = 'DoSomething'
  }
  Step 'lines and connectors' {
    $h = $t.Shapes.AddLine(20, 380, 120, 420); $h.Name = 'Line'; $h.Line.EndArrowheadStyle = 2; $h.Line.BeginArrowheadStyle = 6; $h.Line.Weight = 2.25; $h.Line.EndArrowheadLength = 3; $h.Line.EndArrowheadWidth = 3
    $a = $t.Shapes.AddShape(1, 160, 370, 70, 40); $a.Name = 'From'; $b = $t.Shapes.AddShape(9, 330, 430, 70, 40); $b.Name = 'To'
    $h = $t.Shapes.AddConnector(1, 0, 0, 10, 10); $h.Name = 'Straight'; $h.ConnectorFormat.BeginConnect($a, 1); $h.ConnectorFormat.EndConnect($b, 1)
    $h = $t.Shapes.AddConnector(2, 0, 0, 10, 10); $h.Name = 'Elbow'; $h.ConnectorFormat.BeginConnect($a, 4); $h.ConnectorFormat.EndConnect($b, 3); $h.Line.EndArrowheadStyle = 2
    $h = $t.Shapes.AddConnector(3, 0, 0, 10, 10); $h.Name = 'Curved'; $h.ConnectorFormat.BeginConnect($a, 3); $h.ConnectorFormat.EndConnect($b, 5)
    $f = $t.Shapes.BuildFreeform(0, 450, 380); $f.AddNodes(0, 0, 520, 380); $f.AddNodes(1, 1, 560, 400, 560, 440, 500, 450); $f.AddNodes(0, 0, 450, 380); $h = $f.ConvertToShape(); $h.Name = 'Freeform'
  }
  Step 'every connector route' {
    $c = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $c.Name = 'Routes'; $n = 0
    foreach ($type in 2, 3) { foreach ($d in @(150, 90), @(-150, 90), @(150, -90), @(-150, -90)) { foreach ($i in 1..4) { foreach ($j in 1..4) {
      $x = 200 + ($n % 8) * 420; $y = 130 + [Math]::Floor($n / 8) * 260; $n++
      $a = $c.Shapes.AddShape(1, $x, $y, 60, 40); $b = $c.Shapes.AddShape(1, $x + $d[0], $y + $d[1], 60, 40); $a.Name = "a$n"; $b.Name = "b$n"
      $h = $c.Shapes.AddConnector($type, 0, 0, 5, 5); $h.Name = "r$n $type $i-$j"; $h.ConnectorFormat.BeginConnect($a, $i); $h.ConnectorFormat.EndConnect($b, $j)
    } } } }
  }
  Step 'groups, pictures' {
    $p = $t.Shapes.AddPicture($png, 0, -1, 600, 370, 90, 60); $p.Name = 'Photo'
    $p2 = $t.Shapes.AddPicture($png, 0, -1, 710, 370, 90, 60); $p2.Name = 'Cropped'; $p2.PictureFormat.CropLeft = 20; $p2.PictureFormat.CropTop = 10; $p2.Rotation = 15; $p2.Line.Visible = -1; $p2.Line.Weight = 2
    $a = $t.Shapes.AddShape(1, 20, 500, 60, 40); $a.Name = 'G box'; $b = $t.Shapes.AddShape(9, 100, 520, 60, 40); $b.Name = 'G oval'
    $in = $t.Shapes.Range([object[]]@('G box', 'G oval')).Group(); $in.Name = 'Inner'
    $q = $t.Shapes.AddPicture($png, 0, -1, 180, 500, 60, 40); $q.Name = 'G photo'
    $co = $t.Shapes.AddChart2(-1, 51, 260, 490, 200, 110); $co.Name = 'G chart'
    $gr = $t.Shapes.Range([object[]]@('Inner', 'G photo', 'G chart')).Group(); $gr.Name = 'Outer'; $gr.Width = $gr.Width * 1.2
    $a = $t.Shapes.AddShape(1, 480, 500, 40, 30); $a.Name = 'T box'; $b = $t.Shapes.AddShape(9, 500, 540, 40, 30); $b.Name = 'T oval'; $b.Rotation = 90
    $gr = $t.Shapes.Range([object[]]@('T box', 'T oval')).Group(); $gr.Name = 'Turned group'; $gr.Rotation = 30
  }
  Step 'smart art' { $sa = $t.Shapes.AddSmartArt($xl.SmartArtLayouts.Item(1), 560, 460, 260, 150); $sa.Name = 'Diagram'; $sa.SmartArt.AllNodes.Item(1).TextFrame2.TextRange.Text = 'One'; $sa.SmartArt.AllNodes.Item(2).TextFrame2.TextRange.Text = 'Two' }
  $f = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $f.Name = 'Controls'
  $f.Range('A1').Value2 = 'Red'; $f.Range('A2').Value2 = 'Green'; $f.Range('A3').Value2 = 'Blue'; $f.Range('A4').Value2 = 'Black'
  Step 'form controls' {
    $names = 'Button', 'Check', 'Drop', 'Edit', 'Group', 'Label', 'List', 'Option', 'Scroll', 'Spin'
    foreach ($k in 0, 1, 2, 4, 5, 6, 7, 8, 9) { $h = $f.Shapes.AddFormControl($k, 150 + ($k % 5) * 130, 20 + [Math]::Floor($k / 5) * 110, 110, 60); $h.Name = $names[$k] }
    $x = $f.Shapes.Item('Button'); $x.OnAction = 'RunMe'; $x.TextFrame.Characters().Text = 'Run it'
    $x = $f.Shapes.Item('Check').ControlFormat; $x.LinkedCell = '$C$1'; $x.Value = 1; $f.Shapes.Item('Check').TextFrame.Characters().Text = 'Agree'
    $x = $f.Shapes.Item('Drop').ControlFormat; $x.ListFillRange = '$A$1:$A$4'; $x.LinkedCell = '$C$2'; $x.DropDownLines = 3; $x.ListIndex = 2
    $x = $f.Shapes.Item('List').ControlFormat; $x.ListFillRange = '$A$1:$A$4'; $x.LinkedCell = '$C$3'; $x.ListIndex = 3
    $x = $f.Shapes.Item('Option').ControlFormat; $x.LinkedCell = '$C$4'; $x.Value = 1
    $h = $f.Shapes.AddFormControl(7, 410, 200, 110, 20); $h.Name = 'Option 2'
    $x = $f.Shapes.Item('Scroll').ControlFormat; $x.Min = 5; $x.Max = 50; $x.SmallChange = 2; $x.LargeChange = 7; $x.LinkedCell = '$C$5'; $x.Value = 15
    $x = $f.Shapes.Item('Spin').ControlFormat; $x.Min = 0; $x.Max = 9; $x.LinkedCell = 'Looks!$A$1'; $x.Value = 4
  }
  Step 'checkboxes in cells' {
    $k = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $k.Name = 'Checks'
    $k.Range('A1').Value2 = 'Done'; $k.Range('B1').Value2 = 'Task'
    $k.Range('A2:A5').CellControl.SetCheckbox(); $k.Range('A3').Value2 = $true; $k.Range('A4').Formula = '=1=1'
    $k.Range('A5').Interior.Color = Rgb 255 230 150; $k.Range('A3').Font.Color = Rgb 200 0 0; $k.Range('A3').Font.Size = 16
  }
  $n = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $n.Name = 'Comments'
  Step 'threads' {
    $c = $n.Range('B2').AddCommentThreaded("Is this right?`nSecond line"); [void]$c.AddReply('Yes, checked.'); [void]$c.AddReply('Thanks')
    $c = $n.Range('B5').AddCommentThreaded('Old question'); [void]$c.AddReply('Answered'); $c.Resolved = $true
  }
  Step 'notes' {
    $c = $n.Range('E2').AddComment('A plain note')
    $c = $n.Range('E5').AddComment("Bold start`nthen text"); $c.Visible = $true; $c.Shape.Left = 400; $c.Shape.Top = 120; $c.Shape.Width = 200; $c.Shape.Height = 80
    $c.Shape.TextFrame.Characters(1, 4).Font.Bold = $true; $c.Shape.TextFrame.Characters(6, 5).Font.Color = 255; $c.Shape.Fill.ForeColor.RGB = Rgb 200 230 255
  }
  [void]$wb.Worksheets.Item(1).Activate()
  $wb.SaveAs($path, 51)
  $wb.Close($false)
} finally {
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Remove-Item -LiteralPath $png -ErrorAction SilentlyContinue
  Start-Sleep -Milliseconds 500
  if ($xlPid) { Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force -Confirm:$false }
}
