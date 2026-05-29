param(
    [string]$SourcePath = $(Get-ChildItem 'C:\Users\Duxim\Desktop' -Filter '*论文初稿*45页版*.docx' | Select-Object -First 1 -ExpandProperty FullName),
    [string]$OutputPath = 'C:\Users\Duxim\Desktop\金冉冉论文终稿-格式整改版.docx'
)

$ErrorActionPreference = 'Stop'

function Get-TrimmedText {
    param($Paragraph)
    if (-not $Paragraph) { return '' }
    return ((($Paragraph.Range.Text -replace "`r", '' -replace "`a", '') -replace ([string][char]0x200B), '')).Trim()
}

function Find-ParagraphIndexByExact {
    param($Document, [string]$Text, [int]$Start = 1)
    for ($i = $Start; $i -le $Document.Paragraphs.Count; $i++) {
        if ((Get-TrimmedText $Document.Paragraphs.Item($i)) -eq $Text) {
            return $i
        }
    }
    return $null
}

function Find-ParagraphIndexByContains {
    param($Document, [string]$Text, [int]$Start = 1)
    for ($i = $Start; $i -le $Document.Paragraphs.Count; $i++) {
        if ((Get-TrimmedText $Document.Paragraphs.Item($i)).Contains($Text)) {
            return $i
        }
    }
    return $null
}

function Replace-All {
    param($Range, [string]$FindText, [string]$ReplaceText)
    $find = $Range.Find
    $find.ClearFormatting()
    $find.Replacement.ClearFormatting()
    $find.Text = $FindText
    $find.Replacement.Text = $ReplaceText
    $find.Forward = $true
    $find.Wrap = 1
    $find.Format = $false
    $find.MatchCase = $false
    $find.MatchWholeWord = $false
    $find.MatchWildcards = $false
    $find.Execute($FindText, $false, $false, $false, $false, $false, $true, 1, $false, $ReplaceText, 2) | Out-Null
}

function Set-RangeFont {
    param(
        $Range,
        [string]$Ascii = 'Times New Roman',
        [string]$East = '宋体',
        [double]$Size = 12,
        [Nullable[int]]$Bold = $null
    )
    $Range.Font.Name = $Ascii
    $Range.Font.NameFarEast = $East
    $Range.Font.Size = $Size
    if ($null -ne $Bold) {
        $Range.Font.Bold = $Bold.Value
    }
}

function Set-ParagraphLayout {
    param(
        $Paragraph,
        [int]$Alignment,
        [double]$FirstLineIndent = 0,
        [double]$LeftIndent = 0,
        [double]$RightIndent = 0,
        [double]$SpaceBefore = 0,
        [double]$SpaceAfter = 0,
        [int]$LineSpacingRule = 1
    )
    $pf = $Paragraph.Range.ParagraphFormat
    $pf.Alignment = $Alignment
    $pf.FirstLineIndent = $FirstLineIndent
    $pf.LeftIndent = $LeftIndent
    $pf.RightIndent = $RightIndent
    $pf.SpaceBefore = $SpaceBefore
    $pf.SpaceAfter = $SpaceAfter
    $pf.LineSpacingRule = $LineSpacingRule
}

function Apply-LabelFormat {
    param(
        $Paragraph,
        [int]$LabelChars,
        [string]$LabelAscii = 'Times New Roman',
        [string]$LabelEast = '黑体',
        [string]$BodyAscii = 'Times New Roman',
        [string]$BodyEast = '楷体',
        [double]$Size = 12
    )
    $textLen = $Paragraph.Range.Characters.Count
    if ($textLen -lt 2) { return }
    Set-RangeFont -Range $Paragraph.Range -Ascii $BodyAscii -East $BodyEast -Size $Size -Bold 0
    $count = [Math]::Min($LabelChars, $textLen - 1)
    if ($count -gt 0) {
        $labelRange = $Paragraph.Range.Duplicate
        $labelRange.End = $labelRange.Start + $count
        Set-RangeFont -Range $labelRange -Ascii $LabelAscii -East $LabelEast -Size $Size -Bold 1
    }
}

function Insert-EquationTableBetween {
    param(
        $Document,
        [string]$AfterContains,
        [string]$BeforeContains,
        [string]$EquationText,
        [string]$NumberText
    )

    $afterIndex = Find-ParagraphIndexByContains -Document $Document -Text $AfterContains
    if (-not $afterIndex) { throw "未找到公式前锚点：$AfterContains" }
    $beforeIndex = Find-ParagraphIndexByContains -Document $Document -Text $BeforeContains -Start ($afterIndex + 1)
    if (-not $beforeIndex) { throw "未找到公式后锚点：$BeforeContains" }

    $start = $Document.Paragraphs.Item($afterIndex).Range.End
    $end = $Document.Paragraphs.Item($beforeIndex).Range.Start
    $deleteRange = $Document.Range($start, $end)
    $deleteRange.Text = ''

    $insertRange = $Document.Range($start, $start)
    $table = $Document.Tables.Add($insertRange, 1, 3)
    $table.Borders.Enable = 0
    $table.AllowAutoFit = $false
    $table.Rows.Alignment = 0

    $table.Columns.Item(1).PreferredWidth = 60
    $table.Columns.Item(2).PreferredWidth = 300
    $table.Columns.Item(3).PreferredWidth = 80

    $cell1 = $table.Cell(1, 1).Range
    $cell1.End = $cell1.End - 1
    $cell1.Text = ''

    $eqRange = $table.Cell(1, 2).Range
    $eqRange.End = $eqRange.End - 1
    $eqRange.Text = $EquationText
    Set-RangeFont -Range $eqRange -Ascii 'Cambria Math' -East 'Cambria Math' -Size 12 -Bold 0
    try {
        $Document.OMaths.Add($eqRange) | Out-Null
        $Document.OMaths.Item($Document.OMaths.Count).BuildUp()
    } catch {
        # 保留线性公式文本作为回退
    }

    $noRange = $table.Cell(1, 3).Range
    $noRange.End = $noRange.End - 1
    $noRange.Text = "($NumberText)"
    Set-RangeFont -Range $noRange -Ascii 'Times New Roman' -East '宋体' -Size 12 -Bold 0

    $table.Cell(1, 2).Range.ParagraphFormat.Alignment = 1
    $table.Cell(1, 3).Range.ParagraphFormat.Alignment = 2
    $table.Range.ParagraphFormat.SpaceBefore = 0
    $table.Range.ParagraphFormat.SpaceAfter = 0
    $table.Range.ParagraphFormat.LineSpacingRule = 1
}

function Replace-Chapter8 {
    param($Document)

    $headingIndex = Find-ParagraphIndexByExact -Document $Document -Text '8总结'
    if (-not $headingIndex) {
        $headingIndex = Find-ParagraphIndexByExact -Document $Document -Text '8总结与展望'
    }
    if (-not $headingIndex) { throw '未找到第8章标题。' }

    $refIndex = Find-ParagraphIndexByExact -Document $Document -Text '参考文献'
    if (-not $refIndex) { throw '未找到参考文献标题。' }

    $Document.Paragraphs.Item($headingIndex).Range.Text = '8总结与展望'
    $bodyStart = $Document.Paragraphs.Item($headingIndex).Range.End
    $bodyEnd = $Document.Paragraphs.Item($refIndex).Range.Start

    $newText = @"
8.1研究总结
本文围绕大学教学排课这一实际问题，完成了《基于 Django 的大学智能排课算法与系统开发》的分析、设计、实现与测试工作。针对传统人工排课效率低、冲突检查不及时、资源分配不直观以及后续调整缺少统一记录等问题，本文结合高校排课业务特点，设计并实现了一套面向院系级教学管理场景的智能排课系统。系统采用 Django 框架进行开发，在统一数据模型基础上实现了基础数据维护、教学任务管理、自动排课、手工排课、课表查询、空闲教室查询、权限管理和操作日志记录等功能，较完整地覆盖了排课业务从输入到生成再到维护的主要环节。
在算法方面，本文并未简单套用复杂智能优化算法，而是结合系统实际规模和业务规则，采用了约束筛选、启发式排序、候选评分、回溯搜索和贪心补排相结合的排课策略。该策略以教学任务为核心，以时间片和教室为分配对象，在保证教师、班级、教室和课程需求等硬约束成立的基础上，通过评分函数兼顾教师日负载、班级日负载、教学任务分布和教室使用均衡性。测试结果表明，当前系统已排节次为 31，总节次为 31，课表完成率达到 100.0%，未排节次为 0，教室利用率为 11.1%。这一结果说明，本文所实现的系统能够在当前院系级数据规模下生成完整且无明显硬冲突的课表，并支持后续人工调整与结果维护，基本达到了课题预期目标。
总体来看，本文完成的不仅是一个排课算法实验，而是一套能够运行、能够管理、能够查询并能够调整的大学智能排课系统。通过本课题的研究与实现，可以验证 Python 与 Django 技术栈在教育管理类系统开发中的适用性，也表明基于启发式搜索思想构建排课系统具有较好的工程可行性和应用价值。
8.2后续展望
虽然本文已经完成了大学智能排课系统的基本设计与实现，并在当前测试数据条件下取得了较好的运行效果，但从更大规模和更复杂教学场景来看，系统仍有进一步完善和扩展的空间。后续可以在现有约束筛选、回溯搜索和贪心补排的基础上，引入更多细粒度约束，例如单双周安排、课程连续性、教师偏好权重和合班授课规则，并结合更复杂的优化算法进一步提升课表质量。
在系统功能方面，后续还可以继续扩展课表导出、调课审批、历史版本比对、统计报表分析等功能，并根据实际部署需要逐步考虑前后端分离、数据库迁移和多用户并发访问等问题。通过不断完善算法、功能和部署方案，该系统有望从毕业设计原型进一步发展为面向更真实教学管理场景的智能排课平台。
"@

    $replaceRange = $Document.Range($bodyStart, $bodyEnd)
    $replaceRange.Text = $newText
}

function Style-ImageParagraphSlash {
    param($Paragraph)
    $text = Get-TrimmedText $Paragraph
    if ($text -eq '/' -and $Paragraph.Range.InlineShapes.Count -gt 0) {
        try {
            $charRange = $Paragraph.Range.Characters.Item(1)
            $charRange.Font.Color = 16777215
            $charRange.Font.Size = 1
        } catch {
        }
        $Paragraph.Range.ParagraphFormat.Alignment = 1
        $Paragraph.Range.ParagraphFormat.SpaceAfter = 0
        $Paragraph.Range.ParagraphFormat.SpaceBefore = 0
    }
}

function Replace-ChartImage {
    param($Document, [string]$CaptionText, [string]$ImagePath)
    if (-not (Test-Path $ImagePath)) { return }
    $captionIndex = Find-ParagraphIndexByExact -Document $Document -Text $CaptionText
    if (-not $captionIndex) { return }
    $imagePara = $Document.Paragraphs.Item($captionIndex - 1)
    while ($imagePara.Range.InlineShapes.Count -gt 0) {
        $imagePara.Range.InlineShapes.Item(1).Delete()
    }
    $imageRange = $imagePara.Range
    $imageRange.Text = ''
    $shape = $Document.InlineShapes.AddPicture($ImagePath, $false, $true, $imageRange)
    $shape.Width = 400
    $imagePara.Range.ParagraphFormat.Alignment = 1
}

if (-not (Test-Path $SourcePath)) {
    throw "未找到原始文档：$SourcePath"
}

Copy-Item -LiteralPath $SourcePath -Destination $OutputPath -Force

$word = $null
$doc = $null

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($OutputPath)

    # 先修正明显的文字、编号与统计数据
    $doc.Content.Select() | Out-Null

    $orderedReplacements = @(
        @{Find='图6-12'; Replace='图21'},
        @{Find='图6-11'; Replace='图20'},
        @{Find='图6-10'; Replace='图19'},
        @{Find='图6-9'; Replace='图18'},
        @{Find='图6-8'; Replace='图17'},
        @{Find='图6-7'; Replace='图16'},
        @{Find='图6-6'; Replace='图15'},
        @{Find='图6-5'; Replace='图14'},
        @{Find='图6-4'; Replace='图13'},
        @{Find='图6-3'; Replace='图12'},
        @{Find='图6-2'; Replace='图11'},
        @{Find='图6-1'; Replace='图10'},
        @{Find='图5-2'; Replace='图8'},
        @{Find='图5-1'; Replace='图7'},
        @{Find='图4-3'; Replace='图6'},
        @{Find='图4-2'; Replace='图5'},
        @{Find='图4-1'; Replace='图4'},
        @{Find='图7 测试数据与排课指标图'; Replace='图22 测试数据与排课指标图'},
        @{Find='图6 手工排课冲突校验流程图'; Replace='图9 手工排课冲突校验流程图'},
        @{Find='5-1 排课模型与约束体系图'; Replace='图7 排课模型与约束体系图'},
        @{Find='4-1 系统总体架构图'; Replace='图4 系统总体架构图'},
        @{Find='表12'; Replace='表9'},
        @{Find='表11'; Replace='表8'},
        @{Find='式（2-1）'; Replace='式（1）'},
        @{Find='式（2-2）'; Replace='式（2）'},
        @{Find='式（5-1）'; Replace='式（3）'},
        @{Find='式（5-2）'; Replace='式（4）'},
        @{Find='式（5-3）'; Replace='式（5）'},
        @{Find='式（5-4）'; Replace='式（6）'},
        @{Find='式（5-5）'; Replace='式（7）'},
        @{Find='式（7）'; Replace='式（8）'},
        @{Find='operations.The'; Replace='operations. The'},
        @{Find='Web开发'; Replace='Web 开发'},
        @{Find='当前演示数据包含7名教师、7间教室、5个班级、11门课程、14条教学任务和40个时间片，系统生成29条排课记录'; Replace='当前演示数据包含7名教师、7间教室、5个班级、11门课程、15条教学任务和40个时间片，系统生成31条排课记录'},
        @{Find='14 course offerings and 40 time slots. The system generates 29 timetable entries'; Replace='15 course offerings and 40 time slots. The system generates 31 timetable entries'},
        @{Find='当前系统已排节次为 29，总节次为 29'; Replace='当前系统已排节次为 31，总节次为 31'},
        @{Find='实际使用 29 个，对应教室利用率为 10.4%'; Replace='实际使用 31 个，对应教室利用率为 11.1%'},
        @{Find='教学任务数为 14，总节次和已排节次均为 29'; Replace='教学任务数为 15，总节次和已排节次均为 31'},
        @{Find='图中同时给出了教室利用率 10.4%'; Replace='图中同时给出了教室利用率 11.1%'},
        @{Find='8总结'; Replace='8总结与展望'},
        @{Find='6.1 登录界面的实现'; Replace='6.1登录界面的实现'},
        @{Find='6.2 管理员功能界面实现'; Replace='6.2管理员功能界面实现'},
        @{Find='关键词：'; Replace='关键词：'},
        @{Find='。。'; Replace='。'}
    )

    foreach ($item in $orderedReplacements) {
        Replace-All -Range $doc.Content -FindText $item.Find -ReplaceText $item.Replace
    }

    # 重建第8章，顺便补齐 8.1 / 8.2
    Replace-Chapter8 -Document $doc

    # 修复显示公式
    Insert-EquationTableBetween -Document $doc -AfterContains '其候选取值域可表示为式' -BeforeContains '如式（1）所示' -EquationText 'D_i={(t,r)∣t∈T, r∈R}' -NumberText '1'
    Insert-EquationTableBetween -Document $doc -AfterContains '理论上的组合数量可表示为式' -BeforeContains '如式（2）所示' -EquationText 'S=m^n' -NumberText '2'
    Insert-EquationTableBetween -Document $doc -AfterContains '可表示为式（3）。' -BeforeContains '如式（3）所示' -EquationText 'T={(o_i,k)∣o_i∈O, 1≤k≤s_i}' -NumberText '3'
    Insert-EquationTableBetween -Document $doc -AfterContains '可表示为式（4）。' -BeforeContains '如式（4）所示' -EquationText 'R_i={r∈R∣cap(r)≥size(c_i) ∧ type(r)=need(o_i)}' -NumberText '4'
    Insert-EquationTableBetween -Document $doc -AfterContains '可表示为式（5）。' -BeforeContains '式（5）表示' -EquationText 'S_i=A_i, A_i≠∅;  S_i=S, A_i=∅' -NumberText '5'
    Insert-EquationTableBetween -Document $doc -AfterContains '可表示为式（6）。' -BeforeContains '如式（6）所示' -EquationText 'slot∉B_T(t_i) ∧ slot∉B_C(c_i) ∧ slot∉B_R(r_i)' -NumberText '6'
    Insert-EquationTableBetween -Document $doc -AfterContains '综合衡量' -BeforeContains '如式（7）所示' -EquationText 'score=3L_T(day)+3L_C(day)+4L_O(day)+U_r' -NumberText '7'
    Insert-EquationTableBetween -Document $doc -AfterContains '则教室利用率可按式（8）计算：' -BeforeContains '如式（8）所示' -EquationText 'U=N_s/(N_room×N_slot)×100%' -NumberText '8'

    # 替换测试图表
    Replace-ChartImage -Document $doc -CaptionText '图22 测试数据与排课指标图' -ImagePath 'D:\毕设\论文图\图7-1_测试数据与排课指标图.png'

    # 标题与摘要区格式
    $pTitleCn = Find-ParagraphIndexByExact -Document $doc -Text '基于Django的大学智能排课算法与系统开发'
    if ($pTitleCn) {
        Set-RangeFont -Range $doc.Paragraphs.Item($pTitleCn).Range -Ascii 'Times New Roman' -East '黑体' -Size 16 -Bold 1
        Set-ParagraphLayout -Paragraph $doc.Paragraphs.Item($pTitleCn) -Alignment 1 -FirstLineIndent 0 -SpaceAfter 0 -LineSpacingRule 1
    }
    $pAuthorCn = Find-ParagraphIndexByExact -Document $doc -Text '金冉冉'
    if ($pAuthorCn) {
        Set-RangeFont -Range $doc.Paragraphs.Item($pAuthorCn).Range -Ascii 'Times New Roman' -East '宋体' -Size 14 -Bold 0
        Set-ParagraphLayout -Paragraph $doc.Paragraphs.Item($pAuthorCn) -Alignment 1 -FirstLineIndent 0 -SpaceAfter 0 -LineSpacingRule 1
    }
    $pAffCn = Find-ParagraphIndexByExact -Document $doc -Text '南京信息工程大学计算机学院、网络空间安全学院，江苏 南京 210044'
    if ($pAffCn) {
        Set-RangeFont -Range $doc.Paragraphs.Item($pAffCn).Range -Ascii 'Times New Roman' -East '宋体' -Size 10.5 -Bold 0
        Set-ParagraphLayout -Paragraph $doc.Paragraphs.Item($pAffCn) -Alignment 1 -FirstLineIndent 0 -SpaceAfter 0 -LineSpacingRule 1
    }
    $pAbsCn = Find-ParagraphIndexByContains -Document $doc -Text '摘要：'
    if ($pAbsCn) {
        Apply-LabelFormat -Paragraph $doc.Paragraphs.Item($pAbsCn) -LabelChars 3 -LabelAscii 'Times New Roman' -LabelEast '黑体' -BodyAscii 'Times New Roman' -BodyEast '楷体' -Size 12
        Set-ParagraphLayout -Paragraph $doc.Paragraphs.Item($pAbsCn) -Alignment 3 -FirstLineIndent 0 -SpaceAfter 0 -LineSpacingRule 1
    }
    $pKeyCn = Find-ParagraphIndexByContains -Document $doc -Text '关键词：'
    if ($pKeyCn) {
        Apply-LabelFormat -Paragraph $doc.Paragraphs.Item($pKeyCn) -LabelChars 4 -LabelAscii 'Times New Roman' -LabelEast '黑体' -BodyAscii 'Times New Roman' -BodyEast '楷体' -Size 12
        Set-ParagraphLayout -Paragraph $doc.Paragraphs.Item($pKeyCn) -Alignment 3 -FirstLineIndent 0 -SpaceAfter 0 -LineSpacingRule 1
    }

    $pTitleEn = Find-ParagraphIndexByContains -Document $doc -Text 'Design and Development of a Django-Based Intelligent University Timetabling System'
    if ($pTitleEn) {
        Set-RangeFont -Range $doc.Paragraphs.Item($pTitleEn).Range -Ascii 'Times New Roman' -East 'Times New Roman' -Size 16 -Bold 1
        Set-ParagraphLayout -Paragraph $doc.Paragraphs.Item($pTitleEn) -Alignment 1 -FirstLineIndent 0 -SpaceAfter 0 -LineSpacingRule 1
    }
    $pAuthorEn = Find-ParagraphIndexByExact -Document $doc -Text 'Ranran Jin'
    if ($pAuthorEn) {
        Set-RangeFont -Range $doc.Paragraphs.Item($pAuthorEn).Range -Ascii 'Times New Roman' -East 'Times New Roman' -Size 14 -Bold 0
        Set-ParagraphLayout -Paragraph $doc.Paragraphs.Item($pAuthorEn) -Alignment 1 -FirstLineIndent 0 -SpaceAfter 0 -LineSpacingRule 1
    }
    $pAffEn = Find-ParagraphIndexByContains -Document $doc -Text 'School of Computer Science, NUIST'
    if ($pAffEn) {
        Set-RangeFont -Range $doc.Paragraphs.Item($pAffEn).Range -Ascii 'Times New Roman' -East 'Times New Roman' -Size 10.5 -Bold 0
        Set-ParagraphLayout -Paragraph $doc.Paragraphs.Item($pAffEn) -Alignment 1 -FirstLineIndent 0 -SpaceAfter 0 -LineSpacingRule 1
    }
    $pAbsEn = Find-ParagraphIndexByContains -Document $doc -Text 'Abstract:'
    if ($pAbsEn) {
        Apply-LabelFormat -Paragraph $doc.Paragraphs.Item($pAbsEn) -LabelChars 9 -LabelAscii 'Times New Roman' -LabelEast 'Times New Roman' -BodyAscii 'Times New Roman' -BodyEast 'Times New Roman' -Size 12
        Set-ParagraphLayout -Paragraph $doc.Paragraphs.Item($pAbsEn) -Alignment 3 -FirstLineIndent 0 -SpaceAfter 0 -LineSpacingRule 1
    }
    $pKeyEn = Find-ParagraphIndexByContains -Document $doc -Text 'Keywords:'
    if ($pKeyEn) {
        Apply-LabelFormat -Paragraph $doc.Paragraphs.Item($pKeyEn) -LabelChars 9 -LabelAscii 'Times New Roman' -LabelEast 'Times New Roman' -BodyAscii 'Times New Roman' -BodyEast 'Times New Roman' -Size 12
        Set-ParagraphLayout -Paragraph $doc.Paragraphs.Item($pKeyEn) -Alignment 3 -FirstLineIndent 0 -SpaceAfter 0 -LineSpacingRule 1
    }

    # 目录与 TOC 样式
    $tocTitle = Find-ParagraphIndexByExact -Document $doc -Text '目录'
    if ($tocTitle) {
        $doc.Paragraphs.Item($tocTitle).Range.Text = '目　　　录'
        Set-RangeFont -Range $doc.Paragraphs.Item($tocTitle).Range -Ascii 'Times New Roman' -East '黑体' -Size 16 -Bold 1
        Set-ParagraphLayout -Paragraph $doc.Paragraphs.Item($tocTitle) -Alignment 1 -FirstLineIndent 0 -SpaceAfter 12 -LineSpacingRule 1
    }
    try {
        $doc.Styles.Item('TOC 1').Font.Name = 'Times New Roman'
        $doc.Styles.Item('TOC 1').Font.NameFarEast = '黑体'
        $doc.Styles.Item('TOC 1').Font.Size = 14
        $doc.Styles.Item('TOC 1').Font.Bold = 1
        $doc.Styles.Item('TOC 1').ParagraphFormat.Alignment = 0
        $doc.Styles.Item('TOC 1').ParagraphFormat.LeftIndent = 0
        $doc.Styles.Item('TOC 1').ParagraphFormat.FirstLineIndent = 0

        $doc.Styles.Item('TOC 2').Font.Name = 'Times New Roman'
        $doc.Styles.Item('TOC 2').Font.NameFarEast = '宋体'
        $doc.Styles.Item('TOC 2').Font.Size = 12
        $doc.Styles.Item('TOC 2').Font.Bold = 0
        $doc.Styles.Item('TOC 2').ParagraphFormat.Alignment = 0
        $doc.Styles.Item('TOC 2').ParagraphFormat.LeftIndent = 24
        $doc.Styles.Item('TOC 2').ParagraphFormat.FirstLineIndent = 0

        $doc.Styles.Item('TOC 3').Font.Name = 'Times New Roman'
        $doc.Styles.Item('TOC 3').Font.NameFarEast = '宋体'
        $doc.Styles.Item('TOC 3').Font.Size = 12
        $doc.Styles.Item('TOC 3').Font.Bold = 0
        $doc.Styles.Item('TOC 3').ParagraphFormat.Alignment = 0
        $doc.Styles.Item('TOC 3').ParagraphFormat.LeftIndent = 48
        $doc.Styles.Item('TOC 3').ParagraphFormat.FirstLineIndent = 0
    } catch {
    }

    # 主体、标题、图表题、参考文献与致谢格式
    $refHeadingIndex = Find-ParagraphIndexByExact -Document $doc -Text '参考文献'
    $ackHeadingIndex = Find-ParagraphIndexByExact -Document $doc -Text '致 谢'
    if (-not $ackHeadingIndex) {
        $ackHeadingIndex = Find-ParagraphIndexByExact -Document $doc -Text '致谢'
    }
    if ($ackHeadingIndex) {
        $doc.Paragraphs.Item($ackHeadingIndex).Range.Text = '致　　　谢'
    }

    for ($i = 1; $i -le $doc.Paragraphs.Count; $i++) {
        $para = $doc.Paragraphs.Item($i)
        $text = Get-TrimmedText $para
        if (-not $text) { continue }

        Style-ImageParagraphSlash -Paragraph $para

        if ($text -match '^\d+[^.\d]') {
            Set-RangeFont -Range $para.Range -Ascii 'Times New Roman' -East '黑体' -Size 14 -Bold 1
            Set-ParagraphLayout -Paragraph $para -Alignment 0 -FirstLineIndent 0 -SpaceBefore 6 -SpaceAfter 6 -LineSpacingRule 1
            continue
        }
        if ($text -match '^\d+\.\d+') {
            Set-RangeFont -Range $para.Range -Ascii 'Times New Roman' -East '黑体' -Size 12 -Bold 1
            Set-ParagraphLayout -Paragraph $para -Alignment 0 -FirstLineIndent 0 -SpaceBefore 3 -SpaceAfter 3 -LineSpacingRule 1
            continue
        }
        if ($text -eq '参考文献') {
            Set-RangeFont -Range $para.Range -Ascii 'Times New Roman' -East '黑体' -Size 14 -Bold 1
            Set-ParagraphLayout -Paragraph $para -Alignment 0 -FirstLineIndent 0 -SpaceBefore 6 -SpaceAfter 6 -LineSpacingRule 1
            continue
        }
        if ($text -eq '致　　　谢') {
            try { $para.Style = $doc.Styles.Item('Heading 1') } catch {}
            Set-RangeFont -Range $para.Range -Ascii 'Times New Roman' -East '黑体' -Size 14 -Bold 1
            Set-ParagraphLayout -Paragraph $para -Alignment 1 -FirstLineIndent 0 -SpaceBefore 6 -SpaceAfter 6 -LineSpacingRule 1
            continue
        }
        if ($text -match '^(图|表|算法)\d+') {
            Set-RangeFont -Range $para.Range -Ascii 'Times New Roman' -East '宋体' -Size 10.5 -Bold 0
            Set-ParagraphLayout -Paragraph $para -Alignment 1 -FirstLineIndent 0 -SpaceBefore 3 -SpaceAfter 3 -LineSpacingRule 1
            continue
        }

        if ($refHeadingIndex -and $i -gt $refHeadingIndex -and (-not $ackHeadingIndex -or $i -lt $ackHeadingIndex)) {
            Set-RangeFont -Range $para.Range -Ascii 'Times New Roman' -East '宋体' -Size 12 -Bold 0
            Set-ParagraphLayout -Paragraph $para -Alignment 3 -FirstLineIndent 0 -SpaceBefore 0 -SpaceAfter 0 -LineSpacingRule 1
            continue
        }
        if ($ackHeadingIndex -and $i -gt $ackHeadingIndex) {
            Set-RangeFont -Range $para.Range -Ascii 'Times New Roman' -East '楷体' -Size 12 -Bold 0
            Set-ParagraphLayout -Paragraph $para -Alignment 3 -FirstLineIndent 24 -SpaceBefore 0 -SpaceAfter 0 -LineSpacingRule 1
            continue
        }
        if ($i -ge 81) {
            Set-RangeFont -Range $para.Range -Ascii 'Times New Roman' -East '宋体' -Size 12 -Bold 0
            Set-ParagraphLayout -Paragraph $para -Alignment 3 -FirstLineIndent 24 -SpaceBefore 0 -SpaceAfter 0 -LineSpacingRule 1
        }
    }

    # 表格内部统一为小一号
    foreach ($table in @($doc.Tables)) {
        Set-RangeFont -Range $table.Range -Ascii 'Times New Roman' -East '宋体' -Size 10.5 -Bold 0
        $table.Range.ParagraphFormat.Alignment = 1
        $table.Range.ParagraphFormat.FirstLineIndent = 0
        $table.Range.ParagraphFormat.SpaceBefore = 0
        $table.Range.ParagraphFormat.SpaceAfter = 0
        $table.Range.ParagraphFormat.LineSpacingRule = 1
        if ($table.Rows.Count -ge 1) {
            $table.Rows.Item(1).Range.Font.Bold = 1
        }
    }

    # 更新目录
    if ($doc.TablesOfContents.Count -gt 0) {
        $doc.TablesOfContents.Item(1).Update()
    }

    $doc.Save()
    Write-Output $OutputPath
}
finally {
    if ($doc -ne $null) {
        try { $doc.Close([ref]$false) } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
    }
    if ($word -ne $null) {
        try { $word.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
    }
    [gc]::Collect()
    [gc]::WaitForPendingFinalizers()
}
