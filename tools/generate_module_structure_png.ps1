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
    $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(78, 96, 118), 3.2)
    $pen.EndCap = [System.Drawing.Drawing2D.LineCap]::ArrowAnchor
    $Graphics.DrawLine($pen, $X1, $Y1, $X2, $Y2)
    $pen.Dispose()
}

$text = @{
    title = S @(0x667A,0x80FD,0x6392,0x8BFE,0x7CFB,0x7EDF,0x529F,0x80FD,0x6A21,0x5757,0x7ED3,0x6784)
    root = S @(0x667A,0x80FD,0x6392,0x8BFE,0x7CFB,0x7EDF)
    basic = S @(0x57FA,0x7840,0x6570,0x636E,0x7BA1,0x7406)
    schedule = S @(0x6559,0x5B66,0x4EFB,0x52A1,0x4E0E,0x6392,0x8BFE,0x7BA1,0x7406)
    query = S @(0x8BFE,0x8868,0x67E5,0x8BE2)
    permission = S @(0x6743,0x9650,0x4E0E,0x65E5,0x5FD7)
    teacher = S @(0x6559,0x5E08,0x5DE5,0x4F5C,0x6A21,0x5757)
    basic_sub = S @(0x6559,0x5E08,0x3001,0x73ED,0x7EA7,0x3001,0x8BFE,0x7A0B,0x3001,0x6559,0x5BA4,0x3001,0x65F6,0x95F4,0x7247)
    schedule_sub = S @(0x81EA,0x52A8,0x6392,0x8BFE,0x3001,0x624B,0x5DE5,0x8C03,0x6574,0x3001,0x51B2,0x7A81,0x6821,0x9A8C)
    query_sub = S @(0x73ED,0x7EA7,0x8BFE,0x8868,0x3001,0x6559,0x5E08,0x8BFE,0x8868,0x3001,0x6559,0x5BA4,0x8BFE,0x8868)
    permission_sub = S @(0x767B,0x5F55,0x8BA4,0x8BC1,0x3001,0x89D2,0x8272,0x63A7,0x5236,0x3001,0x64CD,0x4F5C,0x8BB0,0x5F55)
    teacher_sub = S @(0x4E2A,0x4EBA,0x8BFE,0x8868,0x67E5,0x770B,0x3001,0x53EF,0x7528,0x65F6,0x95F4,0x7EF4,0x62A4)
}

$outDir = Join-Path $PSScriptRoot "..\\thesis_assets"
$outFile = Join-Path $outDir "fig_module_structure.png"
New-Item -ItemType Directory -Path $outDir -Force | Out-Null

$bmp = New-Object System.Drawing.Bitmap(1400, 920)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit

$bg = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
$g.FillRectangle($bg, 0, 0, 1400, 920)
$bg.Dispose()

$titleFont = New-Object System.Drawing.Font("Microsoft YaHei", 23, [System.Drawing.FontStyle]::Bold)
$rootFont = New-Object System.Drawing.Font("Microsoft YaHei", 21, [System.Drawing.FontStyle]::Bold)
$moduleFont = New-Object System.Drawing.Font("Microsoft YaHei", 17, [System.Drawing.FontStyle]::Bold)
$subFont = New-Object System.Drawing.Font("Microsoft YaHei", 12)

$darkBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(34, 50, 70))
$subBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(78, 92, 108))

Draw-CenteredText -Graphics $g -Text $text.title -Font $titleFont -Brush $darkBrush -X 0 -Y 22 -Width 1400 -Height 42

Draw-RoundedBox -Graphics $g -X 520 -Y 95 -Width 360 -Height 78 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(255, 241, 175)) -BorderColor ([System.Drawing.Color]::FromArgb(112, 126, 146))
Draw-CenteredText -Graphics $g -Text $text.root -Font $rootFont -Brush $darkBrush -X 520 -Y 95 -Width 360 -Height 78

$boxes = @(
    @{ x = 90; y = 290; w = 220; h = 92; c = [System.Drawing.Color]::FromArgb(212,232,250); title = $text.basic; sub = $text.basic_sub },
    @{ x = 360; y = 290; w = 300; h = 92; c = [System.Drawing.Color]::FromArgb(214,240,223); title = $text.schedule; sub = $text.schedule_sub },
    @{ x = 720; y = 290; w = 220; h = 92; c = [System.Drawing.Color]::FromArgb(255,232,205); title = $text.query; sub = $text.query_sub },
    @{ x = 990; y = 290; w = 220; h = 92; c = [System.Drawing.Color]::FromArgb(226,221,251); title = $text.permission; sub = $text.permission_sub },
    @{ x = 550; y = 610; w = 300; h = 92; c = [System.Drawing.Color]::FromArgb(252,222,228); title = $text.teacher; sub = $text.teacher_sub }
)

foreach ($b in $boxes) {
    Draw-RoundedBox -Graphics $g -X $b.x -Y $b.y -Width $b.w -Height $b.h -Radius 14 -FillColor $b.c -BorderColor ([System.Drawing.Color]::FromArgb(112, 126, 146))
    Draw-CenteredText -Graphics $g -Text $b.title -Font $moduleFont -Brush $darkBrush -X $b.x -Y ($b.y + 8) -Width $b.w -Height 38

    Draw-RoundedBox -Graphics $g -X ($b.x - 5) -Y ($b.y + 116) -Width ($b.w + 10) -Height 74 -Radius 12 -FillColor ([System.Drawing.Color]::White) -BorderColor ([System.Drawing.Color]::FromArgb(180, 192, 206)) -BorderWidth 1.8
    Draw-CenteredText -Graphics $g -Text $b.sub -Font $subFont -Brush $subBrush -X ($b.x - 5) -Y ($b.y + 126) -Width ($b.w + 10) -Height 50
}

Draw-Arrow -Graphics $g -X1 700 -Y1 175 -X2 200 -Y2 286
Draw-Arrow -Graphics $g -X1 700 -Y1 175 -X2 510 -Y2 286
Draw-Arrow -Graphics $g -X1 700 -Y1 175 -X2 830 -Y2 286
Draw-Arrow -Graphics $g -X1 700 -Y1 175 -X2 1100 -Y2 286
Draw-Arrow -Graphics $g -X1 700 -Y1 175 -X2 700 -Y2 606

Draw-Arrow -Graphics $g -X1 200 -Y1 384 -X2 200 -Y2 404
Draw-Arrow -Graphics $g -X1 510 -Y1 384 -X2 510 -Y2 404
Draw-Arrow -Graphics $g -X1 830 -Y1 384 -X2 830 -Y2 404
Draw-Arrow -Graphics $g -X1 1100 -Y1 384 -X2 1100 -Y2 404
Draw-Arrow -Graphics $g -X1 700 -Y1 704 -X2 700 -Y2 724

$bmp.Save($outFile, [System.Drawing.Imaging.ImageFormat]::Png)

$subBrush.Dispose()
$darkBrush.Dispose()
$subFont.Dispose()
$moduleFont.Dispose()
$rootFont.Dispose()
$titleFont.Dispose()
$g.Dispose()
$bmp.Dispose()

Write-Output $outFile
