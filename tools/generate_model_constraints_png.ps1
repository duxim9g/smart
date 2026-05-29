$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

function S {
    param([int[]]$Codes)
    return -join ($Codes | ForEach-Object { [char]$_ })
}

function New-RoundedRectPath {
    param(
        [float]$X,
        [float]$Y,
        [float]$Width,
        [float]$Height,
        [float]$Radius
    )
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $Radius * 2
    $path.AddArc($X, $Y, $d, $d, 180, 90)
    $path.AddArc($X + $Width - $d, $Y, $d, $d, 270, 90)
    $path.AddArc($X + $Width - $d, $Y + $Height - $d, $d, $d, 0, 90)
    $path.AddArc($X, $Y + $Height - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    return $path
}

function Draw-RoundedBox {
    param(
        [System.Drawing.Graphics]$Graphics,
        [float]$X,
        [float]$Y,
        [float]$Width,
        [float]$Height,
        [float]$Radius,
        [System.Drawing.Color]$FillColor,
        [System.Drawing.Color]$BorderColor,
        [float]$BorderWidth = 2
    )
    $path = New-RoundedRectPath -X $X -Y $Y -Width $Width -Height $Height -Radius $Radius
    $brush = New-Object System.Drawing.SolidBrush($FillColor)
    $pen = New-Object System.Drawing.Pen($BorderColor, $BorderWidth)
    $Graphics.FillPath($brush, $path)
    $Graphics.DrawPath($pen, $path)
    $brush.Dispose()
    $pen.Dispose()
    $path.Dispose()
}

function Draw-CenteredText {
    param(
        [System.Drawing.Graphics]$Graphics,
        [string]$Text,
        [System.Drawing.Font]$Font,
        [System.Drawing.Brush]$Brush,
        [float]$X,
        [float]$Y,
        [float]$Width,
        [float]$Height
    )
    $format = New-Object System.Drawing.StringFormat
    $format.Alignment = [System.Drawing.StringAlignment]::Center
    $format.LineAlignment = [System.Drawing.StringAlignment]::Center
    $Graphics.DrawString($Text, $Font, $Brush, (New-Object System.Drawing.RectangleF($X, $Y, $Width, $Height)), $format)
    $format.Dispose()
}

function Draw-Arrow {
    param(
        [System.Drawing.Graphics]$Graphics,
        [float]$X1,
        [float]$Y1,
        [float]$X2,
        [float]$Y2
    )
    $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(82, 98, 118), 3.2)
    $pen.EndCap = [System.Drawing.Drawing2D.LineCap]::ArrowAnchor
    $Graphics.DrawLine($pen, $X1, $Y1, $X2, $Y2)
    $pen.Dispose()
}

$text = @{
    title = S @(0x6392,0x8BFE,0x6A21,0x578B,0x4E0E,0x7EA6,0x675F,0x4F53,0x7CFB,0x56FE)
    task = S @(0x5F00,0x8BFE,0x4EFB,0x52A1,0x96C6,0x5408,0x0020,0x004F)
    task_sub = S @(0x8BFE,0x7A0B,0x3001,0x6559,0x5E08,0x3001,0x73ED,0x7EA7,0x7ED1,0x5B9A)
    unit = S @(0x8282,0x6B21,0x7EA7,0x4EFB,0x52A1,0x96C6,0x5408,0x0020,0x0054)
    unit_sub = S @(0x6309,0x5468,0x8BFE,0x6B21,0x5C55,0x5F00,0x4E3A,0x5F85,0x6392,0x5B50,0x4EFB,0x52A1)
    slot = S @(0x5019,0x9009,0x65F6,0x95F4,0x7247,0x96C6,0x5408,0x0020,0x0053,0x1D62)
    slot_sub = S @(0x6559,0x5E08,0x53EF,0x7528,0x65F6,0x95F4,0x4F18,0x5148,0x7EA6,0x675F)
    room = S @(0x5019,0x9009,0x6559,0x5BA4,0x96C6,0x5408,0x0020,0x0052,0x1D62)
    room_sub = S @(0x5BB9,0x91CF,0x4E0E,0x7C7B,0x578B,0x540C,0x65F6,0x6EE1,0x8DB3)
    hard = S @(0x786C,0x7EA6,0x675F,0x6821,0x9A8C)
    hard_sub = S @(0x6559,0x5E08,0x51B2,0x7A81,0x3001,0x73ED,0x7EA7,0x51B2,0x7A81,0x3001,0x6559,0x5BA4,0x51B2,0x7A81)
    soft = S @(0x8F6F,0x7EA6,0x675F,0x8BC4,0x4F30)
    soft_sub = S @(0x6559,0x5E08,0x8D1F,0x8F7D,0x3001,0x73ED,0x7EA7,0x8D1F,0x8F7D,0x3001,0x6559,0x5BA4,0x5747,0x8861)
    result = S @(0x6392,0x8BFE,0x7ED3,0x679C,0x96C6,0x5408)
    result_sub = S @(0x751F,0x6210,0x53EF,0x884C,0x8BFE,0x8868,0x7ED3,0x679C)
    avail = S @(0x6559,0x5E08,0x53EF,0x6392,0x65F6,0x95F4,0x0020,0x0041,0x1D62)
    avail_sub = S @(0x82E5,0x672A,0x8BBE,0x7F6E,0x5219,0x9ED8,0x8BA4,0x4E3A,0x5168,0x90E8,0x65F6,0x95F4,0x7247)
    need = S @(0x8BFE,0x7A0B,0x9700,0x6C42,0x4E0E,0x73ED,0x7EA7,0x89C4,0x6A21)
    need_sub = S @(0x6559,0x5BA4,0x7C7B,0x578B,0x3001,0x5BB9,0x91CF,0x3001,0x5468,0x8BFE,0x65F6)
}

$outDir = Join-Path $PSScriptRoot "..\\thesis_assets"
$outFile = Join-Path $outDir "fig_model_constraints.png"
New-Item -ItemType Directory -Path $outDir -Force | Out-Null

$bmp = New-Object System.Drawing.Bitmap(1500, 920)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit

$bg = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
$g.FillRectangle($bg, 0, 0, 1500, 920)
$bg.Dispose()

$titleFont = New-Object System.Drawing.Font("Microsoft YaHei", 24, [System.Drawing.FontStyle]::Bold)
$boxFont = New-Object System.Drawing.Font("Microsoft YaHei", 18, [System.Drawing.FontStyle]::Bold)
$subFont = New-Object System.Drawing.Font("Microsoft YaHei", 12)
$smallFont = New-Object System.Drawing.Font("Microsoft YaHei", 11)

$titleBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(36, 51, 71))
$subBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(84, 98, 113))

Draw-CenteredText -Graphics $g -Text $text.title -Font $titleFont -Brush $titleBrush -X 0 -Y 24 -Width 1500 -Height 40

# Top process boxes
Draw-RoundedBox -Graphics $g -X 90 -Y 120 -Width 260 -Height 92 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(255, 238, 180)) -BorderColor ([System.Drawing.Color]::FromArgb(118, 132, 148))
Draw-CenteredText -Graphics $g -Text $text.task -Font $boxFont -Brush $titleBrush -X 90 -Y 128 -Width 260 -Height 36
Draw-CenteredText -Graphics $g -Text $text.task_sub -Font $subFont -Brush $subBrush -X 100 -Y 165 -Width 240 -Height 28

Draw-RoundedBox -Graphics $g -X 405 -Y 120 -Width 280 -Height 92 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(212, 232, 252)) -BorderColor ([System.Drawing.Color]::FromArgb(118, 132, 148))
Draw-CenteredText -Graphics $g -Text $text.unit -Font $boxFont -Brush $titleBrush -X 405 -Y 128 -Width 280 -Height 36
Draw-CenteredText -Graphics $g -Text $text.unit_sub -Font $subFont -Brush $subBrush -X 420 -Y 165 -Width 250 -Height 28

Draw-RoundedBox -Graphics $g -X 760 -Y 120 -Width 280 -Height 92 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(210, 241, 220)) -BorderColor ([System.Drawing.Color]::FromArgb(118, 132, 148))
Draw-CenteredText -Graphics $g -Text $text.slot -Font $boxFont -Brush $titleBrush -X 760 -Y 128 -Width 280 -Height 36
Draw-CenteredText -Graphics $g -Text $text.slot_sub -Font $subFont -Brush $subBrush -X 775 -Y 165 -Width 250 -Height 28

Draw-RoundedBox -Graphics $g -X 1095 -Y 120 -Width 280 -Height 92 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(255, 228, 204)) -BorderColor ([System.Drawing.Color]::FromArgb(118, 132, 148))
Draw-CenteredText -Graphics $g -Text $text.room -Font $boxFont -Brush $titleBrush -X 1095 -Y 128 -Width 280 -Height 36
Draw-CenteredText -Graphics $g -Text $text.room_sub -Font $subFont -Brush $subBrush -X 1110 -Y 165 -Width 250 -Height 28

# Side constraint input boxes
Draw-RoundedBox -Graphics $g -X 770 -Y 270 -Width 260 -Height 78 -Radius 12 -FillColor ([System.Drawing.Color]::FromArgb(242, 247, 255)) -BorderColor ([System.Drawing.Color]::FromArgb(170, 184, 200))
Draw-CenteredText -Graphics $g -Text $text.avail -Font $smallFont -Brush $titleBrush -X 770 -Y 280 -Width 260 -Height 22
Draw-CenteredText -Graphics $g -Text $text.avail_sub -Font $smallFont -Brush $subBrush -X 780 -Y 304 -Width 240 -Height 28

Draw-RoundedBox -Graphics $g -X 1105 -Y 270 -Width 260 -Height 78 -Radius 12 -FillColor ([System.Drawing.Color]::FromArgb(255, 246, 236)) -BorderColor ([System.Drawing.Color]::FromArgb(170, 184, 200))
Draw-CenteredText -Graphics $g -Text $text.need -Font $smallFont -Brush $titleBrush -X 1105 -Y 280 -Width 260 -Height 22
Draw-CenteredText -Graphics $g -Text $text.need_sub -Font $smallFont -Brush $subBrush -X 1115 -Y 304 -Width 240 -Height 28

# Middle constraint area
Draw-RoundedBox -Graphics $g -X 330 -Y 400 -Width 400 -Height 170 -Radius 16 -FillColor ([System.Drawing.Color]::FromArgb(217, 231, 252)) -BorderColor ([System.Drawing.Color]::FromArgb(118, 132, 148))
Draw-CenteredText -Graphics $g -Text $text.hard -Font $boxFont -Brush $titleBrush -X 330 -Y 417 -Width 400 -Height 36
Draw-CenteredText -Graphics $g -Text $text.hard_sub -Font $subFont -Brush $subBrush -X 360 -Y 468 -Width 340 -Height 28
Draw-CenteredText -Graphics $g -Text (S @(0x5BB9,0x91CF,0x4E0E,0x7C7B,0x578B,0x7EA6,0x675F,0x3001,0x6559,0x5E08,0x65F6,0x95F4,0x7EA6,0x675F)) -Font $subFont -Brush $subBrush -X 360 -Y 505 -Width 340 -Height 28

Draw-RoundedBox -Graphics $g -X 780 -Y 400 -Width 400 -Height 170 -Radius 16 -FillColor ([System.Drawing.Color]::FromArgb(217, 242, 223)) -BorderColor ([System.Drawing.Color]::FromArgb(118, 132, 148))
Draw-CenteredText -Graphics $g -Text $text.soft -Font $boxFont -Brush $titleBrush -X 780 -Y 417 -Width 400 -Height 36
Draw-CenteredText -Graphics $g -Text $text.soft_sub -Font $subFont -Brush $subBrush -X 810 -Y 472 -Width 340 -Height 28
Draw-CenteredText -Graphics $g -Text (S @(0x901A,0x8FC7,0x8BC4,0x5206,0x51FD,0x6570,0x5F15,0x5BFC,0x5019,0x9009,0x6392,0x5E8F)) -Font $subFont -Brush $subBrush -X 810 -Y 509 -Width 340 -Height 28

# Bottom result
Draw-RoundedBox -Graphics $g -X 525 -Y 690 -Width 450 -Height 96 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(248, 222, 229)) -BorderColor ([System.Drawing.Color]::FromArgb(118, 132, 148))
Draw-CenteredText -Graphics $g -Text $text.result -Font $boxFont -Brush $titleBrush -X 525 -Y 700 -Width 450 -Height 34
Draw-CenteredText -Graphics $g -Text $text.result_sub -Font $subFont -Brush $subBrush -X 555 -Y 740 -Width 390 -Height 26

# Arrows
Draw-Arrow -Graphics $g -X1 350 -Y1 166 -X2 405 -Y2 166
Draw-Arrow -Graphics $g -X1 685 -Y1 166 -X2 760 -Y2 166
Draw-Arrow -Graphics $g -X1 1040 -Y1 166 -X2 1095 -Y2 166
Draw-Arrow -Graphics $g -X1 900 -Y1 212 -X2 900 -Y2 266
Draw-Arrow -Graphics $g -X1 1235 -Y1 212 -X2 1235 -Y2 266
Draw-Arrow -Graphics $g -X1 900 -Y1 348 -X2 900 -Y2 396
Draw-Arrow -Graphics $g -X1 1235 -Y1 348 -X2 1035 -Y2 396
Draw-Arrow -Graphics $g -X1 575 -Y1 212 -X2 500 -Y2 396
Draw-Arrow -Graphics $g -X1 900 -Y1 212 -X2 590 -Y2 396
Draw-Arrow -Graphics $g -X1 1180 -Y1 212 -X2 680 -Y2 396
Draw-Arrow -Graphics $g -X1 730 -Y1 486 -X2 780 -Y2 486
Draw-Arrow -Graphics $g -X1 980 -Y1 572 -X2 800 -Y2 686

$bmp.Save($outFile, [System.Drawing.Imaging.ImageFormat]::Png)

$subBrush.Dispose()
$titleBrush.Dispose()
$smallFont.Dispose()
$subFont.Dispose()
$boxFont.Dispose()
$titleFont.Dispose()
$g.Dispose()
$bmp.Dispose()

Write-Output $outFile
