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
    $format.Trimming = [System.Drawing.StringTrimming]::EllipsisCharacter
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
    $format.LineAlignment = [System.Drawing.StringAlignment]::Near
    $Graphics.DrawString($Text, $Font, $Brush, (New-Object System.Drawing.RectangleF($X, $Y, $Width, $Height)), $format)
    $format.Dispose()
}

function Draw-Line {
    param(
        [System.Drawing.Graphics]$Graphics,
        [float]$X1,
        [float]$Y1,
        [float]$X2,
        [float]$Y2
    )
    $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(92, 108, 126), 2.4)
    $Graphics.DrawLine($pen, $X1, $Y1, $X2, $Y2)
    $pen.Dispose()
}

function Draw-Cardinality {
    param(
        [System.Drawing.Graphics]$Graphics,
        [string]$Text,
        [float]$X,
        [float]$Y
    )
    $font = New-Object System.Drawing.Font("Times New Roman", 12, [System.Drawing.FontStyle]::Bold)
    $brush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(64, 77, 92))
    $Graphics.DrawString($Text, $font, $brush, $X, $Y)
    $brush.Dispose()
    $font.Dispose()
}

$text = @{
    title = S @(0x5927,0x5B66,0x667A,0x80FD,0x6392,0x8BFE,0x7CFB,0x7EDF,0x0020,0x0045,0x002D,0x0052,0x0020,0x56FE)
    department = "Department"
    teacher = "Teacher"
    room = "Room"
    classgroup = "ClassGroup"
    course = "Course"
    offering = "CourseOffering"
    timeslot = "Timeslot"
    availability = "TeacherAvailability"
    schedule = "ScheduleEntry"
    log = "ScheduleAdjustmentLog"
    dept_fields = "id, name"
    teacher_fields = "id, name, title,`ndepartment_id, user,`nmax_hours_per_week"
    room_fields = "id, name, capacity,`nroom_type, building"
    class_fields = "id, name, size, year,`ndepartment_id"
    course_fields = "id, code, name,`ndepartment_id, weekly_sessions,`nrequired_room_type"
    offering_fields = "id, course_id, teacher_id,`nclass_group_id, required_sessions,`nstart_week, end_week"
    time_fields = "id, day_of_week, period"
    avail_fields = "id, teacher_id, timeslot_id"
    schedule_fields = "id, offering_id, timeslot_id,`nroom_id"
    log_fields = "id, action, offering_id,`nold_timeslot/new_timeslot,`nold_room/new_room, created_at"
}

$entities = @(
    @{ key = "department"; x = 70; y = 110; w = 220; h = 120; c = [System.Drawing.Color]::FromArgb(255, 238, 177); fields = $text.dept_fields },
    @{ key = "teacher"; x = 370; y = 70; w = 240; h = 155; c = [System.Drawing.Color]::FromArgb(213, 231, 250); fields = $text.teacher_fields },
    @{ key = "classgroup"; x = 370; y = 265; w = 240; h = 125; c = [System.Drawing.Color]::FromArgb(213, 231, 250); fields = $text.class_fields },
    @{ key = "course"; x = 370; y = 430; w = 240; h = 155; c = [System.Drawing.Color]::FromArgb(213, 231, 250); fields = $text.course_fields },
    @{ key = "room"; x = 70; y = 470; w = 220; h = 135; c = [System.Drawing.Color]::FromArgb(255, 228, 204); fields = $text.room_fields },
    @{ key = "timeslot"; x = 70; y = 670; w = 220; h = 110; c = [System.Drawing.Color]::FromArgb(255, 228, 204); fields = $text.time_fields },
    @{ key = "offering"; x = 720; y = 250; w = 280; h = 170; c = [System.Drawing.Color]::FromArgb(204, 239, 218); fields = $text.offering_fields },
    @{ key = "availability"; x = 720; y = 520; w = 280; h = 110; c = [System.Drawing.Color]::FromArgb(226, 220, 251); fields = $text.avail_fields },
    @{ key = "schedule"; x = 1080; y = 250; w = 280; h = 110; c = [System.Drawing.Color]::FromArgb(248, 220, 226); fields = $text.schedule_fields },
    @{ key = "log"; x = 1080; y = 450; w = 280; h = 140; c = [System.Drawing.Color]::FromArgb(248, 220, 226); fields = $text.log_fields }
)

$outDir = Join-Path $PSScriptRoot "..\\thesis_assets"
$outFile = Join-Path $outDir "fig_er_diagram.png"
New-Item -ItemType Directory -Path $outDir -Force | Out-Null

$bmp = New-Object System.Drawing.Bitmap(1480, 920)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit

$bg = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
$g.FillRectangle($bg, 0, 0, 1480, 920)
$bg.Dispose()

$titleFont = New-Object System.Drawing.Font("Microsoft YaHei", 24, [System.Drawing.FontStyle]::Bold)
$entityFont = New-Object System.Drawing.Font("Times New Roman", 17, [System.Drawing.FontStyle]::Bold)
$fieldFont = New-Object System.Drawing.Font("Times New Roman", 11)
$titleBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(36, 50, 68))
$fieldBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(72, 85, 100))

Draw-CenteredText -Graphics $g -Text $text.title -Font $titleFont -Brush $titleBrush -X 0 -Y 22 -Width 1480 -Height 38

foreach ($e in $entities) {
    Draw-RoundedBox -Graphics $g -X $e.x -Y $e.y -Width $e.w -Height $e.h -Radius 14 -FillColor $e.c -BorderColor ([System.Drawing.Color]::FromArgb(113, 126, 142))
    Draw-CenteredText -Graphics $g -Text $text[$e.key] -Font $entityFont -Brush $titleBrush -X $e.x -Y ($e.y + 8) -Width $e.w -Height 30
    $sepPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(160, 172, 188), 1.5)
    $g.DrawLine($sepPen, $e.x + 12, $e.y + 44, $e.x + $e.w - 12, $e.y + 44)
    $sepPen.Dispose()
    Draw-LeftText -Graphics $g -Text $e.fields -Font $fieldFont -Brush $fieldBrush -X ($e.x + 16) -Y ($e.y + 54) -Width ($e.w - 26) -Height ($e.h - 62)
}

# Main relationships
Draw-Line -Graphics $g -X1 290 -Y1 155 -X2 370 -Y2 145
Draw-Cardinality -Graphics $g -Text "1" -X 300 -Y 136
Draw-Cardinality -Graphics $g -Text "N" -X 350 -Y 136

Draw-Line -Graphics $g -X1 290 -Y1 175 -X2 370 -Y2 318
Draw-Cardinality -Graphics $g -Text "1" -X 300 -Y 200
Draw-Cardinality -Graphics $g -Text "N" -X 350 -Y 282

Draw-Line -Graphics $g -X1 290 -Y1 195 -X2 370 -Y2 500
Draw-Cardinality -Graphics $g -Text "1" -X 300 -Y 270
Draw-Cardinality -Graphics $g -Text "N" -X 350 -Y 460

Draw-Line -Graphics $g -X1 610 -Y1 150 -X2 720 -Y2 300
Draw-Cardinality -Graphics $g -Text "1" -X 625 -Y 180
Draw-Cardinality -Graphics $g -Text "N" -X 690 -Y 264

Draw-Line -Graphics $g -X1 610 -Y1 320 -X2 720 -Y2 330
Draw-Cardinality -Graphics $g -Text "1" -X 625 -Y 300
Draw-Cardinality -Graphics $g -Text "N" -X 690 -Y 300

Draw-Line -Graphics $g -X1 610 -Y1 510 -X2 720 -Y2 360
Draw-Cardinality -Graphics $g -Text "1" -X 625 -Y 480
Draw-Cardinality -Graphics $g -Text "N" -X 690 -Y 392

Draw-Line -Graphics $g -X1 290 -Y1 725 -X2 720 -Y2 575
Draw-Cardinality -Graphics $g -Text "1" -X 305 -Y 700
Draw-Cardinality -Graphics $g -Text "N" -X 675 -Y 582

Draw-Line -Graphics $g -X1 610 -Y1 150 -X2 720 -Y2 560
Draw-Cardinality -Graphics $g -Text "1" -X 620 -Y 265
Draw-Cardinality -Graphics $g -Text "N" -X 688 -Y 535

Draw-Line -Graphics $g -X1 1000 -Y1 320 -X2 1080 -Y2 305
Draw-Cardinality -Graphics $g -Text "1" -X 1015 -Y 286
Draw-Cardinality -Graphics $g -Text "N" -X 1055 -Y 286

Draw-Line -Graphics $g -X1 290 -Y1 725 -X2 1080 -Y2 318
Draw-Cardinality -Graphics $g -Text "1" -X 360 -Y 690
Draw-Cardinality -Graphics $g -Text "N" -X 1048 -Y 298

Draw-Line -Graphics $g -X1 290 -Y1 535 -X2 1080 -Y2 330
Draw-Cardinality -Graphics $g -Text "1" -X 370 -Y 510
Draw-Cardinality -Graphics $g -Text "N" -X 1048 -Y 318

Draw-Line -Graphics $g -X1 1000 -Y1 370 -X2 1080 -Y2 500
Draw-Cardinality -Graphics $g -Text "1" -X 1015 -Y 395
Draw-Cardinality -Graphics $g -Text "N" -X 1055 -Y 468

$bmp.Save($outFile, [System.Drawing.Imaging.ImageFormat]::Png)

$fieldBrush.Dispose()
$titleBrush.Dispose()
$fieldFont.Dispose()
$entityFont.Dispose()
$titleFont.Dispose()
$g.Dispose()
$bmp.Dispose()

Write-Output $outFile
