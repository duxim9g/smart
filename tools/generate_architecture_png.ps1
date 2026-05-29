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

function Draw-LeftText {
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
    $format.Alignment = [System.Drawing.StringAlignment]::Near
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
    $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(80, 98, 115), 4)
    $pen.EndCap = [System.Drawing.Drawing2D.LineCap]::ArrowAnchor
    $Graphics.DrawLine($pen, $X1, $Y1, $X2, $Y2)
    $pen.Dispose()
}

$text = @{
    title = S @(0x5927,0x5B66,0x667A,0x80FD,0x6392,0x8BFE,0x7CFB,0x7EDF,0x603B,0x4F53,0x67B6,0x6784)
    layer_ui = S @(0x7528,0x6237,0x754C,0x9762,0x5C42)
    admin = S @(0x7BA1,0x7406,0x5458,0x7AEF)
    base_maint = S @(0x57FA,0x7840,0x6570,0x636E,0x7EF4,0x62A4)
    teacher = S @(0x6559,0x5E08,0x7AEF)
    teacher_view = S @(0x4E2A,0x4EBA,0x8BFE,0x8868,0x67E5,0x770B)
    login = S @(0x767B,0x5F55,0x4E0E,0x6743,0x9650,0x5165,0x53E3)
    role = S @(0x89D2,0x8272,0x5206,0x6D41)
    query = S @(0x8BFE,0x8868,0x4E0E,0x7A7A,0x95F2,0x6559,0x5BA4,0x67E5,0x8BE2)
    display = S @(0x7ED3,0x679C,0x5C55,0x793A)
    layer_service = S @(0x4E1A,0x52A1,0x670D,0x52A1,0x5C42)
    auth = S @(0x8BA4,0x8BC1,0x4E0E,0x6743,0x9650)
    auth_detail = S @(0x767B,0x5F55,0x6821,0x9A8C,0x3001,0x89D2,0x8272,0x63A7,0x5236)
    base_data = S @(0x57FA,0x7840,0x6570,0x636E,0x7BA1,0x7406)
    base_detail = S @(0x6559,0x5E08,0x3001,0x73ED,0x7EA7,0x3001,0x8BFE,0x7A0B,0x3001,0x6559,0x5BA4)
    schedule_service = S @(0x6392,0x8BFE,0x4E0E,0x67E5,0x8BE2,0x670D,0x52A1)
    schedule_detail = S @(0x81EA,0x52A8,0x6392,0x8BFE,0x3001,0x624B,0x5DE5,0x8C03,0x6574,0x3001,0x8BFE,0x8868,0x67E5,0x8BE2)
    layer_algo = S @(0x7B97,0x6CD5,0x5904,0x7406,0x5C42)
    candidate = S @(0x5019,0x9009,0x7B5B,0x9009)
    teacher_time = S @(0x6559,0x5E08,0x65F6,0x95F4)
    room_type = S @(0x6559,0x5BA4,0x5BB9,0x91CF,0x4E0E,0x7C7B,0x578B)
    constraint = S @(0x7EA6,0x675F,0x4E0E,0x51B2,0x7A81,0x68C0,0x6D4B)
    constraint_detail = S @(0x6559,0x5E08,0x3001,0x73ED,0x7EA7,0x3001,0x6559,0x5BA4,0x51B2,0x7A81)
    timeslot = S @(0x65F6,0x95F4,0x7247,0x5360,0x7528,0x68C0,0x67E5)
    sort = S @(0x4EFB,0x52A1,0x6392,0x5E8F,0x4E0E,0x6392,0x8BFE,0x6C42,0x89E3)
    backtrack = S @(0x56DE,0x6EAF,0x641C,0x7D22,0x0020,0x002B,0x0020,0x8D2A,0x5FC3,0x8865,0x6392)
    result = S @(0x751F,0x6210,0x53EF,0x884C,0x8BFE,0x8868,0x7ED3,0x679C)
    layer_data = S @(0x6570,0x636E,0x6301,0x4E45,0x5316,0x5C42)
    biz_data = S @(0x57FA,0x7840,0x4E1A,0x52A1,0x6570,0x636E)
    biz_detail = S @(0x6559,0x5E08,0x3001,0x73ED,0x7EA7,0x3001,0x8BFE,0x7A0B,0x7B49)
    task_data = S @(0x6559,0x5B66,0x4EFB,0x52A1,0x6570,0x636E)
    task_detail = S @(0x5F00,0x8BFE,0x5B89,0x6392,0x4E0E,0x7EA6,0x675F,0x8F93,0x5165)
    result_data = S @(0x6392,0x8BFE,0x7ED3,0x679C,0x4E0E,0x65E5,0x5FD7)
    result_detail = S @(0x6392,0x8BFE,0x8BB0,0x5F55,0x3001,0x8C03,0x6574,0x8BB0,0x5F55)
}

$outDir = Join-Path $PSScriptRoot "..\\thesis_assets"
$outFile = Join-Path $outDir "fig_system_architecture.png"
New-Item -ItemType Directory -Path $outDir -Force | Out-Null

$bmp = New-Object System.Drawing.Bitmap(1600, 1080)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit

$bgBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(245, 248, 252))
$g.FillRectangle($bgBrush, 0, 0, 1600, 1080)
$bgBrush.Dispose()

$titleFont = New-Object System.Drawing.Font("Microsoft YaHei", 24, [System.Drawing.FontStyle]::Bold)
$layerFont = New-Object System.Drawing.Font("Microsoft YaHei", 18, [System.Drawing.FontStyle]::Bold)
$boxTitleFont = New-Object System.Drawing.Font("Microsoft YaHei", 16, [System.Drawing.FontStyle]::Bold)
$textFont = New-Object System.Drawing.Font("Microsoft YaHei", 13)
$noteFont = New-Object System.Drawing.Font("Times New Roman", 13)

$darkBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(31, 45, 61))
$normalBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(49, 67, 85))
$noteBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(81, 96, 111))

Draw-CenteredText -Graphics $g -Text $text.title -Font $titleFont -Brush $darkBrush -X 0 -Y 18 -Width 1600 -Height 46

Draw-RoundedBox -Graphics $g -X 210 -Y 110 -Width 1180 -Height 130 -Radius 18 -FillColor ([System.Drawing.Color]::White) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-RoundedBox -Graphics $g -X 210 -Y 110 -Width 260 -Height 130 -Radius 18 -FillColor ([System.Drawing.Color]::FromArgb(252, 235, 170)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.layer_ui -Font $layerFont -Brush $darkBrush -X 210 -Y 110 -Width 260 -Height 130
Draw-LeftText -Graphics $g -Text ($text.admin + "`n" + $text.base_maint) -Font $textFont -Brush $normalBrush -X 550 -Y 138 -Width 160 -Height 76
Draw-LeftText -Graphics $g -Text ($text.teacher + "`n" + $text.teacher_view) -Font $textFont -Brush $normalBrush -X 760 -Y 138 -Width 160 -Height 76
Draw-LeftText -Graphics $g -Text ($text.login + "`n" + $text.role) -Font $textFont -Brush $normalBrush -X 960 -Y 138 -Width 180 -Height 76
Draw-LeftText -Graphics $g -Text ($text.query + "`n" + $text.display) -Font $textFont -Brush $normalBrush -X 1165 -Y 138 -Width 180 -Height 76

Draw-RoundedBox -Graphics $g -X 210 -Y 290 -Width 1180 -Height 170 -Radius 18 -FillColor ([System.Drawing.Color]::White) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-RoundedBox -Graphics $g -X 210 -Y 290 -Width 260 -Height 170 -Radius 18 -FillColor ([System.Drawing.Color]::FromArgb(187, 225, 252)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.layer_service -Font $layerFont -Brush $darkBrush -X 210 -Y 290 -Width 260 -Height 170

Draw-RoundedBox -Graphics $g -X 520 -Y 325 -Width 220 -Height 100 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(238, 247, 255)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.auth -Font $boxTitleFont -Brush $darkBrush -X 520 -Y 342 -Width 220 -Height 28
Draw-CenteredText -Graphics $g -Text $text.auth_detail -Font $textFont -Brush $normalBrush -X 520 -Y 372 -Width 220 -Height 26

Draw-RoundedBox -Graphics $g -X 780 -Y 325 -Width 240 -Height 100 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(238, 247, 255)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.base_data -Font $boxTitleFont -Brush $darkBrush -X 780 -Y 342 -Width 240 -Height 28
Draw-CenteredText -Graphics $g -Text $text.base_detail -Font $textFont -Brush $normalBrush -X 780 -Y 372 -Width 240 -Height 26

Draw-RoundedBox -Graphics $g -X 1060 -Y 325 -Width 280 -Height 100 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(238, 247, 255)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.schedule_service -Font $boxTitleFont -Brush $darkBrush -X 1060 -Y 342 -Width 280 -Height 28
Draw-CenteredText -Graphics $g -Text $text.schedule_detail -Font $textFont -Brush $normalBrush -X 1060 -Y 372 -Width 280 -Height 26

Draw-RoundedBox -Graphics $g -X 210 -Y 510 -Width 1180 -Height 210 -Radius 18 -FillColor ([System.Drawing.Color]::White) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-RoundedBox -Graphics $g -X 210 -Y 510 -Width 260 -Height 210 -Radius 18 -FillColor ([System.Drawing.Color]::FromArgb(201, 240, 214)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.layer_algo -Font $layerFont -Brush $darkBrush -X 210 -Y 510 -Width 260 -Height 210

Draw-RoundedBox -Graphics $g -X 520 -Y 550 -Width 200 -Height 130 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(243, 255, 246)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.candidate -Font $boxTitleFont -Brush $darkBrush -X 520 -Y 568 -Width 200 -Height 28
Draw-CenteredText -Graphics $g -Text $text.teacher_time -Font $textFont -Brush $normalBrush -X 520 -Y 602 -Width 200 -Height 24
Draw-CenteredText -Graphics $g -Text $text.room_type -Font $textFont -Brush $normalBrush -X 520 -Y 632 -Width 200 -Height 24

Draw-RoundedBox -Graphics $g -X 760 -Y 550 -Width 220 -Height 130 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(243, 255, 246)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.constraint -Font $boxTitleFont -Brush $darkBrush -X 760 -Y 568 -Width 220 -Height 28
Draw-CenteredText -Graphics $g -Text $text.constraint_detail -Font $textFont -Brush $normalBrush -X 760 -Y 602 -Width 220 -Height 24
Draw-CenteredText -Graphics $g -Text $text.timeslot -Font $textFont -Brush $normalBrush -X 760 -Y 632 -Width 220 -Height 24

Draw-RoundedBox -Graphics $g -X 1020 -Y 550 -Width 290 -Height 130 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(243, 255, 246)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.sort -Font $boxTitleFont -Brush $darkBrush -X 1020 -Y 568 -Width 290 -Height 28
Draw-CenteredText -Graphics $g -Text $text.backtrack -Font $textFont -Brush $normalBrush -X 1020 -Y 602 -Width 290 -Height 24
Draw-CenteredText -Graphics $g -Text $text.result -Font $textFont -Brush $normalBrush -X 1020 -Y 632 -Width 290 -Height 24

Draw-RoundedBox -Graphics $g -X 210 -Y 770 -Width 1180 -Height 170 -Radius 18 -FillColor ([System.Drawing.Color]::White) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-RoundedBox -Graphics $g -X 210 -Y 770 -Width 260 -Height 170 -Radius 18 -FillColor ([System.Drawing.Color]::FromArgb(230, 212, 255)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.layer_data -Font $layerFont -Brush $darkBrush -X 210 -Y 770 -Width 260 -Height 170

Draw-RoundedBox -Graphics $g -X 520 -Y 805 -Width 250 -Height 100 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(250, 245, 255)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.biz_data -Font $boxTitleFont -Brush $darkBrush -X 520 -Y 822 -Width 250 -Height 28
Draw-CenteredText -Graphics $g -Text $text.biz_detail -Font $textFont -Brush $normalBrush -X 520 -Y 852 -Width 250 -Height 26

Draw-RoundedBox -Graphics $g -X 815 -Y 805 -Width 220 -Height 100 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(250, 245, 255)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.task_data -Font $boxTitleFont -Brush $darkBrush -X 815 -Y 822 -Width 220 -Height 28
Draw-CenteredText -Graphics $g -Text $text.task_detail -Font $textFont -Brush $normalBrush -X 815 -Y 852 -Width 220 -Height 26

Draw-RoundedBox -Graphics $g -X 1080 -Y 805 -Width 260 -Height 100 -Radius 14 -FillColor ([System.Drawing.Color]::FromArgb(250, 245, 255)) -BorderColor ([System.Drawing.Color]::FromArgb(108, 127, 147))
Draw-CenteredText -Graphics $g -Text $text.result_data -Font $boxTitleFont -Brush $darkBrush -X 1080 -Y 822 -Width 260 -Height 28
Draw-CenteredText -Graphics $g -Text $text.result_detail -Font $textFont -Brush $normalBrush -X 1080 -Y 852 -Width 260 -Height 26

Draw-Arrow -Graphics $g -X1 800 -Y1 240 -X2 800 -Y2 286
Draw-Arrow -Graphics $g -X1 800 -Y1 460 -X2 800 -Y2 506
Draw-Arrow -Graphics $g -X1 800 -Y1 720 -X2 800 -Y2 766
Draw-Arrow -Graphics $g -X1 1200 -Y1 425 -X2 1200 -Y2 540
Draw-Arrow -Graphics $g -X1 620 -Y1 680 -X2 620 -Y2 795
Draw-Arrow -Graphics $g -X1 925 -Y1 680 -X2 925 -Y2 795
Draw-Arrow -Graphics $g -X1 1210 -Y1 680 -X2 1210 -Y2 795

Draw-CenteredText -Graphics $g -Text "B/S layered architecture separates UI, services, scheduling logic and data storage." -Font $noteFont -Brush $noteBrush -X 100 -Y 970 -Width 1400 -Height 34

$bmp.Save($outFile, [System.Drawing.Imaging.ImageFormat]::Png)

$noteBrush.Dispose()
$normalBrush.Dispose()
$darkBrush.Dispose()
$noteFont.Dispose()
$textFont.Dispose()
$boxTitleFont.Dispose()
$layerFont.Dispose()
$titleFont.Dispose()
$g.Dispose()
$bmp.Dispose()

Write-Output $outFile
