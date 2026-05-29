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

function Draw-Diamond {
    param(
        [System.Drawing.Graphics]$Graphics,
        [float]$CenterX,
        [float]$CenterY,
        [float]$Width,
        [float]$Height,
        [System.Drawing.Color]$FillColor,
        [System.Drawing.Color]$BorderColor
    )
    $points = @(
        (New-Object System.Drawing.PointF($CenterX, ($CenterY - $Height / 2))),
        (New-Object System.Drawing.PointF(($CenterX + $Width / 2), $CenterY)),
        (New-Object System.Drawing.PointF($CenterX, ($CenterY + $Height / 2))),
        (New-Object System.Drawing.PointF(($CenterX - $Width / 2), $CenterY))
    )
    $brush = New-Object System.Drawing.SolidBrush($FillColor)
    $pen = New-Object System.Drawing.Pen($BorderColor, 2)
    $Graphics.FillPolygon($brush, $points)
    $Graphics.DrawPolygon($pen, $points)
    $brush.Dispose()
    $pen.Dispose()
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
    $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(79, 96, 118), 3.2)
    $pen.EndCap = [System.Drawing.Drawing2D.LineCap]::ArrowAnchor
    $Graphics.DrawLine($pen, $X1, $Y1, $X2, $Y2)
    $pen.Dispose()
}

$text = @{
    title = S @(0x591A,0x7EA6,0x675F,0x6392,0x8BFE,0x7B97,0x6CD5,0x6D41,0x7A0B,0x56FE)
    step1 = S @(0x8BFB,0x53D6,0x5F00,0x8BFE,0x4EFB,0x52A1,0x3001,0x65F6,0x95F4,0x7247,0x3001,0x6559,0x5BA4,0x548C,0x6559,0x5E08,0x53EF,0x7528,0x65F6,0x95F4)
    step2 = S @(0x62C6,0x5206,0x8282,0x6B21,0x7EA7,0x4EFB,0x52A1)
    step3 = S @(0x751F,0x6210,0x5019,0x9009,0x6559,0x5BA4,0x4E0E,0x53EF,0x9009,0x65F6,0x95F4,0x7247)
    step4 = S @(0x6309,0x7EA6,0x675F,0x7D27,0x5EA6,0x5BF9,0x4EFB,0x52A1,0x6392,0x5E8F)
    step5 = S @(0x8BA1,0x7B97,0x5019,0x9009,0x5B89,0x6392,0x8BC4,0x5206)
    step6 = S @(0x56DE,0x6EAF,0x641C,0x7D22,0x5C1D,0x8BD5,0x5019,0x9009,0x65B9,0x6848)
    step7 = S @(0x68C0,0x67E5,0x6559,0x5E08,0x3001,0x73ED,0x7EA7,0x3001,0x6559,0x5BA4,0x51B2,0x7A81)
    decision = S @(0x56DE,0x6EAF,0x662F,0x5426,0x6210,0x529F)
    yes = "Yes"
    no = "No"
    greedy = S @(0x542F,0x7528,0x8D2A,0x5FC3,0x8865,0x6392)
    output = S @(0x8F93,0x51FA,0x6392,0x8BFE,0x7ED3,0x679C,0x4E0E,0x672A,0x6392,0x4EFB,0x52A1)
}

$outDir = Join-Path $PSScriptRoot "..\\thesis_assets"
$outFile = Join-Path $outDir "fig_algorithm_flow.png"
New-Item -ItemType Directory -Path $outDir -Force | Out-Null

$bmp = New-Object System.Drawing.Bitmap(1200, 1040)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit

$bg = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
$g.FillRectangle($bg, 0, 0, 1200, 1040)
$bg.Dispose()

$titleFont = New-Object System.Drawing.Font("Microsoft YaHei", 23, [System.Drawing.FontStyle]::Bold)
$stepFont = New-Object System.Drawing.Font("Microsoft YaHei", 15, [System.Drawing.FontStyle]::Bold)
$smallFont = New-Object System.Drawing.Font("Microsoft YaHei", 12, [System.Drawing.FontStyle]::Bold)
$darkBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(36, 50, 70))

Draw-CenteredText -Graphics $g -Text $text.title -Font $titleFont -Brush $darkBrush -X 0 -Y 24 -Width 1200 -Height 40

$steps = @(
    @{ y = 100; t = $text.step1; c = [System.Drawing.Color]::FromArgb(216,231,251) },
    @{ y = 180; t = $text.step2; c = [System.Drawing.Color]::FromArgb(211,241,220) },
    @{ y = 260; t = $text.step3; c = [System.Drawing.Color]::FromArgb(255,238,184) },
    @{ y = 340; t = $text.step4; c = [System.Drawing.Color]::FromArgb(248,221,227) },
    @{ y = 420; t = $text.step5; c = [System.Drawing.Color]::FromArgb(216,231,251) },
    @{ y = 500; t = $text.step6; c = [System.Drawing.Color]::FromArgb(226,220,250) },
    @{ y = 580; t = $text.step7; c = [System.Drawing.Color]::FromArgb(255,230,208) }
)

foreach ($s in $steps) {
    Draw-RoundedBox -Graphics $g -X 255 -Y $s.y -Width 690 -Height 56 -Radius 12 -FillColor $s.c -BorderColor ([System.Drawing.Color]::FromArgb(118,132,148))
    Draw-CenteredText -Graphics $g -Text $s.t -Font $stepFont -Brush $darkBrush -X 290 -Y ($s.y + 8) -Width 620 -Height 40
}

for ($i = 0; $i -lt $steps.Count - 1; $i++) {
    Draw-Arrow -Graphics $g -X1 600 -Y1 ($steps[$i].y + 56) -X2 600 -Y2 ($steps[$i + 1].y - 4)
}

# decision node
Draw-Arrow -Graphics $g -X1 600 -Y1 636 -X2 600 -Y2 680
Draw-Diamond -Graphics $g -CenterX 600 -CenterY 740 -Width 300 -Height 120 -FillColor ([System.Drawing.Color]::FromArgb(216, 241, 222)) -BorderColor ([System.Drawing.Color]::FromArgb(118,132,148))
Draw-CenteredText -Graphics $g -Text $text.decision -Font $stepFont -Brush $darkBrush -X 470 -Y 705 -Width 260 -Height 70

# yes branch to output
Draw-Arrow -Graphics $g -X1 750 -Y1 740 -X2 940 -Y2 740
Draw-CenteredText -Graphics $g -Text $text.yes -Font $smallFont -Brush $darkBrush -X 800 -Y 706 -Width 60 -Height 24
Draw-RoundedBox -Graphics $g -X 855 -Y 700 -Width 250 -Height 80 -Radius 12 -FillColor ([System.Drawing.Color]::FromArgb(248,221,227)) -BorderColor ([System.Drawing.Color]::FromArgb(118,132,148))
Draw-CenteredText -Graphics $g -Text $text.output -Font $smallFont -Brush $darkBrush -X 885 -Y 720 -Width 190 -Height 36

# no branch to greedy then output
Draw-Arrow -Graphics $g -X1 450 -Y1 740 -X2 240 -Y2 740
Draw-CenteredText -Graphics $g -Text $text.no -Font $smallFont -Brush $darkBrush -X 340 -Y 706 -Width 50 -Height 24
Draw-RoundedBox -Graphics $g -X 95 -Y 700 -Width 250 -Height 80 -Radius 12 -FillColor ([System.Drawing.Color]::FromArgb(255,244,221)) -BorderColor ([System.Drawing.Color]::FromArgb(118,132,148))
Draw-CenteredText -Graphics $g -Text $text.greedy -Font $smallFont -Brush $darkBrush -X 125 -Y 720 -Width 190 -Height 36
Draw-Arrow -Graphics $g -X1 220 -Y1 780 -X2 220 -Y2 850
Draw-Arrow -Graphics $g -X1 220 -Y1 850 -X2 980 -Y2 850
Draw-Arrow -Graphics $g -X1 980 -Y1 850 -X2 980 -Y2 784

$bmp.Save($outFile, [System.Drawing.Imaging.ImageFormat]::Png)

$darkBrush.Dispose()
$smallFont.Dispose()
$stepFont.Dispose()
$titleFont.Dispose()
$g.Dispose()
$bmp.Dispose()

Write-Output $outFile
