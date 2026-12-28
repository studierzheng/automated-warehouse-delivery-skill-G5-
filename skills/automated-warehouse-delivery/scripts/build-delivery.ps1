[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ModelPath,

    [string]$OutputPath,

    [string]$TemplatePath,

    [switch]$Force
)

$ErrorActionPreference = 'Stop'
$script:skillDirectory = Split-Path -Parent $PSScriptRoot
$script:tableNumber = 0
$script:figureNumber = 0

function Release-ComObject {
    param([object]$Object)
    if ($null -ne $Object) {
        try {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
        }
        catch {
        }
    }
}

function Get-Value {
    param(
        [object]$Object,
        [string]$Name,
        $Default = $null
    )
    if ($null -eq $Object) {
        return $Default
    }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) {
        return $Default
    }
    return $property.Value
}

function Get-Number {
    param(
        [object]$Object,
        [string]$Name,
        [double]$Default = 0
    )
    $value = Get-Value -Object $Object -Name $Name -Default $null
    $number = 0.0
    if ($null -eq $value -or -not [double]::TryParse([string]$value, [ref]$number)) {
        return $Default
    }
    return $number
}

function Convert-ToArray {
    param($Value)
    if ($null -eq $Value) {
        return @()
    }
    return @($Value)
}

function Format-Number {
    param(
        $Value,
        [int]$Decimals = 0
    )
    $number = 0.0
    if ($null -eq $Value -or -not [double]::TryParse([string]$Value, [ref]$number)) {
        return [string]$Value
    }
    return $number.ToString("N$Decimals")
}

function Format-Money {
    param($Value)
    $number = 0.0
    if ($null -eq $Value -or -not [double]::TryParse([string]$Value, [ref]$number)) {
        return [string]$Value
    }
    return "¥$($number.ToString('N0'))"
}

function ConvertTo-SafeFilePart {
    param([string]$Value)
    $safe = [Regex]::Replace($Value, '[^\p{L}\p{N}._-]+', '_').Trim('_', '.')
    if ([string]::IsNullOrWhiteSpace($safe)) {
        return '自动化立库项目'
    }
    return $safe
}

function Set-BaseSelection {
    $script:selection.Style = $script:document.Styles.Item(-1)
    $script:selection.Font.Name = '宋体'
    $script:selection.Font.NameFarEast = '宋体'
    $script:selection.Font.NameAscii = 'Times New Roman'
    $script:selection.Font.Size = 10.5
    $script:selection.Font.Bold = $false
    $script:selection.ParagraphFormat.SpaceAfter = 4
    $script:selection.ParagraphFormat.FirstLineIndent = 0
    $script:selection.ParagraphFormat.LineSpacingRule = 5
    $script:selection.ParagraphFormat.LineSpacing = 16
}

function Add-Heading {
    param(
        [string]$Text,
        [int]$Level
    )
    $style = switch ($Level) {
        1 { -2 }
        2 { -3 }
        default { -4 }
    }
    $script:selection.Style = $script:document.Styles.Item($style)
    $script:selection.ParagraphFormat.Alignment = 0
    $script:selection.ParagraphFormat.FirstLineIndent = 0
    $script:selection.TypeText($Text)
    $script:selection.TypeParagraph()
}

function Add-ParagraphText {
    param(
        [string]$Text,
        [int]$Alignment = 3,
        [switch]$NoIndent
    )
    Set-BaseSelection
    $script:selection.ParagraphFormat.Alignment = $Alignment
    if (-not $NoIndent) {
        $script:selection.ParagraphFormat.CharacterUnitFirstLineIndent = 2
    }
    $script:selection.TypeText($Text)
    $script:selection.TypeParagraph()
}

function Add-Paragraphs {
    param($Paragraphs)
    foreach ($paragraph in @(Convert-ToArray $Paragraphs)) {
        if (-not [string]::IsNullOrWhiteSpace([string]$paragraph)) {
            Add-ParagraphText -Text ([string]$paragraph)
        }
    }
}

function Add-Bullets {
    param($Items)
    foreach ($item in @(Convert-ToArray $Items)) {
        if (-not [string]::IsNullOrWhiteSpace([string]$item)) {
            Set-BaseSelection
            $script:selection.ParagraphFormat.Alignment = 0
            $script:selection.ParagraphFormat.LeftIndent = 18
            $script:selection.ParagraphFormat.CharacterUnitFirstLineIndent = -1
            $script:selection.TypeText("• $item")
            $script:selection.TypeParagraph()
        }
    }
}

function Add-TableCaption {
    param([string]$Title)
    $script:tableNumber++
    $caption = "表 $script:tableNumber  $Title"
    Set-BaseSelection
    $script:selection.ParagraphFormat.Alignment = 1
    $script:selection.Font.Size = 9
    $script:selection.Font.Bold = $true
    $script:selection.TypeText($caption)
    $script:selection.TypeParagraph()
    return $script:tableNumber
}

function Add-FigureCaption {
    param([string]$Title)
    $script:figureNumber++
    $caption = "图 $script:figureNumber  $Title"
    Set-BaseSelection
    $script:selection.ParagraphFormat.Alignment = 1
    $script:selection.Font.Size = 9
    $script:selection.Font.Bold = $true
    $script:selection.TypeText($caption)
    $script:selection.TypeParagraph()
}

function Add-DataTable {
    param(
        [string]$Caption,
        [string[]]$Headers,
        [string[]]$Rows
    )
    [void](Add-TableCaption $Caption)
    $columnCount = $Headers.Count
    $rowCount = $Rows.Count + 1
    $table = $script:document.Tables.Add($script:selection.Range, $rowCount, $columnCount)
    $table.Borders.InsideLineStyle = 1
    $table.Borders.OutsideLineStyle = 1
    $table.Range.Font.Name = '宋体'
    $table.Range.Font.NameFarEast = '宋体'
    $table.Range.Font.Size = 9
    $table.Range.ParagraphFormat.SpaceAfter = 0
    $table.Range.ParagraphFormat.LineSpacingRule = 0
    $table.Rows.Item(1).HeadingFormat = -1
    $table.Rows.Item(1).Range.Font.Bold = $true
    $table.Rows.Item(1).Shading.BackgroundPatternColor = 15132390

    for ($column = 0; $column -lt $columnCount; $column++) {
        $table.Cell(1, $column + 1).Range.Text = $Headers[$column]
        $table.Cell(1, $column + 1).Range.ParagraphFormat.Alignment = 1
    }

    for ($row = 0; $row -lt $Rows.Count; $row++) {
        $cells = ([string]$Rows[$row]).Split('|')
        for ($column = 0; $column -lt $columnCount; $column++) {
            $value = if ($column -lt $cells.Count) { $cells[$column] } else { '' }
            $table.Cell($row + 2, $column + 1).Range.Text = $value
            $table.Cell($row + 2, $column + 1).Range.ParagraphFormat.Alignment = 0
        }
    }

    $table.Rows.Alignment = 1
    $table.AutoFitBehavior(2)
    $script:selection.EndKey(6) | Out-Null
    $script:selection.TypeParagraph()
}

function Add-PageBreak {
    $script:selection.InsertBreak(7)
}

function Add-SimpleFields {
    $section = $script:document.Sections.Item(1)
    $section.PageSetup.DifferentFirstPageHeaderFooter = -1
    $header = $section.Headers.Item(1)
    $header.Range.Text = "$projectName  |  $documentNumber"
    $header.Range.Font.Name = '宋体'
    $header.Range.Font.Size = 8.5
    $header.Range.ParagraphFormat.Alignment = 2
    $header.Range.Font.Color = 6710886

    $footer = $section.Footers.Item(1)
    $footer.Range.Text = ''
    $footer.Range.ParagraphFormat.Alignment = 1
    $footer.Range.Font.Name = '宋体'
    $footer.Range.Font.Size = 8.5

    $range = $footer.Range
    [void]$range.InsertAfter('第 ')
    $range.Collapse(0)
    [void]$script:document.Fields.Add($range, 33)
    $range = $footer.Range
    [void]$range.InsertAfter(' 页 / 共 ')
    $range.Collapse(0)
    [void]$script:document.Fields.Add($range, 26)
    $range = $footer.Range
    [void]$range.InsertAfter(' 页')
}

function New-LayoutImage {
    param(
        [object]$Model,
        [string]$Destination
    )
    Add-Type -AssemblyName System.Drawing
    $site = Get-Value $Model 'site'
    $layout = Get-Value $Model 'layout'
    $length = Get-Number $site 'clear_length_m'
    $width = Get-Number $site 'clear_width_m'
    $areas = @(Convert-ToArray (Get-Value $layout 'areas'))
    $flows = @(Convert-ToArray (Get-Value $layout 'flows'))

    $bitmap = New-Object Drawing.Bitmap(1800, 1200)
    $graphics = [Drawing.Graphics]::FromImage($bitmap)
    $graphics.SmoothingMode = [Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $graphics.TextRenderingHint = [Drawing.Text.TextRenderingHint]::ClearTypeGridFit
    $graphics.Clear([Drawing.Color]::White)

    $titleFont = New-Object Drawing.Font('Microsoft YaHei', 25, [Drawing.FontStyle]::Bold)
    $labelFont = New-Object Drawing.Font('Microsoft YaHei', 15, [Drawing.FontStyle]::Bold)
    $smallFont = New-Object Drawing.Font('Microsoft YaHei', 11, [Drawing.FontStyle]::Regular)
    $black = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(35, 42, 52))
    $blue = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(31, 78, 121))
    $grayPen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(120, 128, 140), 3)
    $plotX = 110.0
    $plotY = 120.0
    $plotWidth = 1580.0
    $plotHeight = 830.0
    $graphics.DrawString('自动化立库总体布局示意', $titleFont, $blue, 70.0, 35.0)
    $scale = [Math]::Min($plotWidth / [Math]::Max($length, 1), $plotHeight / [Math]::Max($width, 1))
    $drawnWidth = $length * $scale
    $drawnHeight = $width * $scale
    $graphics.DrawRectangle($grayPen, [single]$plotX, [single]$plotY, [single]$drawnWidth, [single]$drawnHeight)

    $palette = @(
        [Drawing.Color]::FromArgb(219, 238, 250),
        [Drawing.Color]::FromArgb(222, 239, 229),
        [Drawing.Color]::FromArgb(255, 238, 211),
        [Drawing.Color]::FromArgb(232, 226, 246),
        [Drawing.Color]::FromArgb(242, 230, 220),
        [Drawing.Color]::FromArgb(224, 239, 241),
        [Drawing.Color]::FromArgb(235, 235, 235)
    )
    $format = New-Object Drawing.StringFormat
    $format.Alignment = [Drawing.StringAlignment]::Center
    $format.LineAlignment = [Drawing.StringAlignment]::Center
    $areaCenters = @{}
    for ($index = 0; $index -lt $areas.Count; $index++) {
        $area = $areas[$index]
        $name = [string](Get-Value $area 'name' "区域$($index + 1)")
        $x = Get-Number $area 'x_m'
        $y = Get-Number $area 'y_m'
        $areaWidth = Get-Number $area 'width_m'
        $areaDepth = Get-Number $area 'depth_m'
        $pixelX = $plotX + $x * $scale
        $pixelY = $plotY + ($width - $y - $areaDepth) * $scale
        $pixelWidth = $areaWidth * $scale
        $pixelHeight = $areaDepth * $scale
        $rectangle = [Drawing.RectangleF]::new([single]$pixelX, [single]$pixelY, [single]$pixelWidth, [single]$pixelHeight)
        $brush = New-Object Drawing.SolidBrush($palette[$index % $palette.Count])
        $graphics.FillRectangle($brush, $rectangle)
        $areaPen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(100, 120, 150), 2)
        $graphics.DrawRectangle($areaPen, [single]$pixelX, [single]$pixelY, [single]$pixelWidth, [single]$pixelHeight)
        $text = "$name`n$([Math]::Round($areaWidth, 1)) m × $([Math]::Round($areaDepth, 1)) m"
        $graphics.DrawString($text, $labelFont, $black, $rectangle, $format)
        $areaCenters[$name] = New-Object Drawing.PointF([single]($pixelX + $pixelWidth / 2), [single]($pixelY + $pixelHeight / 2))
        $areaPen.Dispose()
        $brush.Dispose()
    }

    $flowPen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(210, 90, 45), 3)
    $flowPen.DashStyle = [Drawing.Drawing2D.DashStyle]::Dash
    foreach ($flow in $flows) {
        $from = [string](Get-Value $flow 'from' '')
        $to = [string](Get-Value $flow 'to' '')
        $missingEndpoints = @()
        if (-not $areaCenters.ContainsKey($from)) { $missingEndpoints += "起点「$from」" }
        if (-not $areaCenters.ContainsKey($to)) { $missingEndpoints += "终点「$to」" }
        if ($missingEndpoints.Count -gt 0) {
            Write-Warning "流程「$([string](Get-Value $flow 'name' ''))」的$($missingEndpoints -join '、')不是 layout.areas 中的区域名称，未绘制箭头。"
            continue
        }
        $start = $areaCenters[$from]
        $end = $areaCenters[$to]
        $graphics.DrawLine($flowPen, $start, $end)
        $angle = [Math]::Atan2($end.Y - $start.Y, $end.X - $start.X)
        $arrowSize = 15.0
        $point1 = New-Object Drawing.PointF(
            [single]($end.X - $arrowSize * [Math]::Cos($angle - 0.5)),
            [single]($end.Y - $arrowSize * [Math]::Sin($angle - 0.5))
        )
        $point2 = New-Object Drawing.PointF(
            [single]($end.X - $arrowSize * [Math]::Cos($angle + 0.5)),
            [single]($end.Y - $arrowSize * [Math]::Sin($angle + 0.5))
        )
        $graphics.FillPolygon((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(210, 90, 45))), @($end, $point1, $point2))
    }

    $graphics.DrawString("场地净尺寸：$length m（东西）× $width m（南北）", $smallFont, $black, 110.0, 970.0)
    $graphics.DrawString('说明：概念布局示意，不替代施工定位图；坐标原点为西南角，橙色虚线表示主要物流方向。', $smallFont, $black, 110.0, 1005.0)
    $legendLeft = 110.0
    $legendTop = 1048.0
    $legendIconSize = 22.0
    $legendGap = 22.0
    $legendMaxWidth = 1800.0 - $legendLeft - 90.0
    $legendNames = @()
    $maxLegendItemWidth = $legendIconSize + 8.0
    for ($index = 0; $index -lt $areas.Count; $index++) {
        $legendName = [string](Get-Value $areas[$index] 'name' '')
        $legendNames += $legendName
        if (-not [string]::IsNullOrWhiteSpace($legendName)) {
            $measuredWidth = $graphics.MeasureString($legendName, $smallFont).Width
            if (($measuredWidth + $legendIconSize + 8.0) -gt $maxLegendItemWidth) {
                $maxLegendItemWidth = $measuredWidth + $legendIconSize + 8.0
            }
        }
    }
    $legendColumns = 1
    if ($legendNames.Count -gt 0) {
        $fittingColumns = [int][Math]::Floor(($legendMaxWidth + $legendGap) / ($maxLegendItemWidth + $legendGap))
        $legendColumns = [Math]::Max(1, [Math]::Min($legendNames.Count, $fittingColumns))
        $legendRows = [int][Math]::Ceiling($legendNames.Count / $legendColumns)
        $legendRowHeight = [Math]::Min(30.0, [Math]::Max(20.0, (1200.0 - $legendTop - 10.0) / $legendRows))
        $legendColumnWidth = $legendMaxWidth / $legendColumns
        for ($index = 0; $index -lt $legendNames.Count; $index++) {
            $legendColumn = $index % $legendColumns
            $legendRow = [int][Math]::Floor($index / $legendColumns)
            $legendX = $legendLeft + $legendColumn * $legendColumnWidth
            $legendY = $legendTop + $legendRow * $legendRowHeight
            $legendBrush = New-Object Drawing.SolidBrush($palette[$index % $palette.Count])
            $graphics.FillRectangle($legendBrush, [single]$legendX, [single]$legendY, [single]$legendIconSize, [single]$legendIconSize)
            $graphics.DrawRectangle($grayPen, [single]$legendX, [single]$legendY, [single]$legendIconSize, [single]$legendIconSize)
            $graphics.DrawString($legendNames[$index], $smallFont, $black, [single]($legendX + 30.0), [single]$legendY)
            $legendBrush.Dispose()
        }
    }

    $bitmap.Save($Destination, [Drawing.Imaging.ImageFormat]::Png)
    $format.Dispose()
    $grayPen.Dispose()
    $flowPen.Dispose()
    $black.Dispose()
    $blue.Dispose()
    $smallFont.Dispose()
    $labelFont.Dispose()
    $titleFont.Dispose()
    $graphics.Dispose()
    $bitmap.Dispose()
}

$modelPathResolved = (Resolve-Path -LiteralPath $ModelPath).Path
$validator = Join-Path $PSScriptRoot 'validate-design.ps1'
$validationOutput = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $validator -ModelPath $modelPathResolved 2>&1
if ($LASTEXITCODE -ne 0) {
    $validationOutput | ForEach-Object { Write-Host $_ }
    throw '设计模型校验失败，未生成 Word。'
}

$model = [IO.File]::ReadAllText($modelPathResolved, [Text.Encoding]::UTF8) | ConvertFrom-Json
$documentInfo = Get-Value $model 'document'
$projectName = [string](Get-Value $documentInfo 'project_name' '自动化立库项目')
$documentNumber = [string](Get-Value $documentInfo 'document_number' 'AW-DEL')

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path (Get-Location) "自动化立库项目交付书_$(ConvertTo-SafeFilePart $projectName)_v1.0.docx"
}
$OutputPath = [IO.Path]::GetFullPath($OutputPath)
if ([IO.Path]::GetExtension($OutputPath).ToLowerInvariant() -ne '.docx') {
    $OutputPath = "$OutputPath.docx"
}
$outputDirectory = [IO.Path]::GetDirectoryName($OutputPath)
if (-not [IO.Directory]::Exists($outputDirectory)) {
    [void][IO.Directory]::CreateDirectory($outputDirectory)
}
if ([IO.File]::Exists($OutputPath) -and -not $Force) {
    throw "输出文件已存在：$OutputPath。使用 -Force 明确覆盖。"
}

if ([string]::IsNullOrWhiteSpace($TemplatePath)) {
    $TemplatePath = Join-Path $script:skillDirectory 'assets\project-delivery-template.docx'
}
$TemplatePath = [IO.Path]::GetFullPath($TemplatePath)
if (-not [IO.File]::Exists($TemplatePath)) {
    & (Join-Path $PSScriptRoot 'create-template.ps1') -OutputPath $TemplatePath
}

$tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath())
$tempDirectory = Join-Path $tempRoot ("automated-warehouse-delivery-" + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($tempDirectory)
$layoutImage = Join-Path $tempDirectory 'layout.png'
New-LayoutImage -Model $model -Destination $layoutImage

$word = $null
$document = $null
$checkDocument = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $document = $word.Documents.Open($TemplatePath, $false, $false, $false)
    $document.Content.Delete()
    $script:document = $document
    $script:selection = $word.Selection
    Add-SimpleFields

    $script:selection.ParagraphFormat.Alignment = 1
    $script:selection.Style = $document.Styles.Item(-63)
    $script:selection.Font.Name = '黑体'
    $script:selection.Font.NameFarEast = '黑体'
    $script:selection.Font.Size = 28
    $script:selection.Font.Bold = $true
    $script:selection.Font.Color = 1973790
    $script:selection.TypeText('自动化立库项目交付书')
    $script:selection.TypeParagraph()
    $script:selection.Font.Size = 20
    $script:selection.TypeText($projectName)
    $script:selection.TypeParagraph()
    $script:selection.TypeParagraph()
    Set-BaseSelection
    $script:selection.ParagraphFormat.Alignment = 1
    $script:selection.Font.Size = 12
    $script:selection.TypeText("甲方：$([string](Get-Value $documentInfo 'customer' ''))`r`n乙方：$([string](Get-Value $documentInfo 'contractor' ''))`r`n文件编号：$documentNumber`r`n版本：$([string](Get-Value $documentInfo 'version' 'V1.0'))`r`n日期：$([string](Get-Value $documentInfo 'date' ''))`r`n$([string](Get-Value $documentInfo 'confidentiality' ''))")
    $script:selection.TypeParagraph()
    Add-PageBreak

    Add-Heading '文档控制' 1
    Add-DataTable -Caption '文档控制信息' -Headers @('项目', '内容') -Rows @(
        "项目名称|$projectName",
        "文件编号|$documentNumber",
        "客户|$([string](Get-Value $documentInfo 'customer' ''))",
        "编制单位|$([string](Get-Value $documentInfo 'contractor' ''))",
        "版本|$([string](Get-Value $documentInfo 'version' 'V1.0'))",
        "日期|$([string](Get-Value $documentInfo 'date' ''))",
        "保密级别|$([string](Get-Value $documentInfo 'confidentiality' ''))"
    )
    Add-ParagraphText -Text '本文件用于课程项目设计评审。方案计算、设备周期和专业接口均应在详细设计阶段按甲方确认资料及现行标准复核。'
    Add-PageBreak

    Add-Heading '目录' 1
    $toc = $document.TablesOfContents.Add($script:selection.Range, $true, 1, 3)
    $script:selection.EndKey(6) | Out-Null
    Add-PageBreak

    $narrative = Get-Value $model 'narrative'
    Add-Heading '执行摘要' 1
    Add-Paragraphs (Get-Value $narrative 'executive_summary')

    Add-Heading '1 项目概述与范围' 1
    Add-Paragraphs (Get-Value $narrative 'project_overview')
    Add-Heading '1.1 项目目标' 2
    Add-Bullets (Get-Value (Get-Value $model 'project') 'objectives')
    Add-Heading '1.2 乙方工作范围' 2
    Add-ParagraphText '纳入本次设计的工作范围：'
    Add-Bullets (Get-Value (Get-Value $model 'project') 'scope_in')
    Add-ParagraphText '不纳入本次设计的工作范围：'
    Add-Bullets (Get-Value (Get-Value $model 'project') 'scope_out')
    Add-Heading '1.3 成功标准' 2
    Add-Bullets (Get-Value (Get-Value $model 'project') 'success_criteria')

    Add-Heading '2 设计依据与标准' 1
    Add-Paragraphs (Get-Value $narrative 'design_basis')
    $basis = Get-Value $model 'basis'
    $standardRows = @()
    foreach ($standard in @(Convert-ToArray (Get-Value $basis 'standards'))) {
        $standardRows += "$([string](Get-Value $standard 'code' ''))|$([string](Get-Value $standard 'name' ''))|$([string](Get-Value $standard 'version_status' ''))|$([string](Get-Value $standard 'application' ''))"
    }
    if ($standardRows.Count -gt 0) {
        Add-DataTable -Caption '设计标准与适用性' -Headers @('编号', '名称', '版本状态', '应用范围') -Rows $standardRows
    }
    Add-Heading '2.1 甲方输入' 2
    Add-Bullets (Get-Value $basis 'customer_inputs')
    Add-Heading '2.2 设计说明' 2
    Add-Bullets (Get-Value $basis 'design_notes')

    Add-Heading '3 甲方需求分析与响应' 1
    Add-Paragraphs (Get-Value $narrative 'requirement_analysis')
    $requirementRows = @()
    foreach ($requirement in @(Convert-ToArray (Get-Value $model 'requirements'))) {
        $requirementRows += "$([string](Get-Value $requirement 'id' ''))|$([string](Get-Value $requirement 'category' ''))|$([string](Get-Value $requirement 'requirement' ''))|$([string](Get-Value $requirement 'design_response' ''))|$([string](Get-Value $requirement 'acceptance' ''))|$([string](Get-Value $requirement 'status' ''))"
    }
    Add-DataTable -Caption '甲方需求与设计响应' -Headers @('编号', '类别', '甲方要求', '设计响应', '验收口径', '状态') -Rows $requirementRows

    Add-Heading '4 物流数据与 SKU 分析' 1
    Add-Paragraphs (Get-Value $narrative 'data_analysis')
    $goods = Get-Value $model 'goods'
    $pallet = Get-Value $goods 'pallet'
    Add-DataTable -Caption '货物单元与业务特征' -Headers @('项目', '参数') -Rows @(
        "SKU 数量|$([string](Get-Value $goods 'sku_count' ''))",
        "搬运单元|$([string](Get-Value $goods 'handling_unit' ''))",
        "托盘尺寸|$([string](Get-Value $pallet 'length_mm' '')) mm × $([string](Get-Value $pallet 'width_mm' '')) mm",
        "含货最大高度|$([string](Get-Value $pallet 'height_mm' '')) mm",
        "最大重量|$([string](Get-Value $pallet 'load_kg' '')) kg",
        "SKU 特征|$([string](Get-Value $goods 'abc_note' ''))",
        "特殊条件|$((@(Convert-ToArray (Get-Value $goods 'special_conditions')) -join '；'))"
    )
    $itemRows = @()
    foreach ($item in @(Convert-ToArray (Get-Value $goods 'items'))) {
        $itemRows += "$([string](Get-Value $item 'group' ''))|$([string](Get-Value $item 'share' ''))|$([string](Get-Value $item 'handling' ''))|$([string](Get-Value $item 'control' ''))"
    }
    if ($itemRows.Count -gt 0) {
        Add-DataTable -Caption '商品分组与存储策略' -Headers @('商品组', '占比', '作业方式', '控制策略') -Rows $itemRows
    }
    $palletDesign = Get-Value $model 'pallet_design' $null
    if ($null -ne $palletDesign) {
        Add-Heading '4.1 托盘设计' 2
        Add-DataTable -Caption '托盘设计参数' -Headers @('项目', '参数') -Rows @(
            "托盘类型|$([string](Get-Value $palletDesign 'type' ''))（$([string](Get-Value $palletDesign 'material' ''))）",
            "外廓尺寸|$([string](Get-Value $palletDesign 'length_mm' '')) mm × $([string](Get-Value $palletDesign 'width_mm' '')) mm × $([string](Get-Value $palletDesign 'height_mm' '')) mm（长×宽×高）",
            "承载能力|动载 $([string](Get-Value $palletDesign 'dynamic_load_kg' '')) kg；静载 $([string](Get-Value $palletDesign 'static_load_kg' '')) kg；货架载荷 $([string](Get-Value $palletDesign 'rack_load_kg' '')) kg",
            "进叉与货架方位|进叉高度 $([string](Get-Value $palletDesign 'entry_height_mm' '')) mm；叉孔宽度 $([string](Get-Value $palletDesign 'fork_opening_width_mm' '')) mm；货架进深方向 $([string](Get-Value $palletDesign 'rack_depth_mm' '')) mm，沿梁方向 $([string](Get-Value $palletDesign 'along_beam_mm' '')) mm",
            "货架支承|$([string](Get-Value $palletDesign 'support_type' ''))",
            "结构|$([string](Get-Value $palletDesign 'deck' ''))",
            "堆叠与备注|$([string](Get-Value $palletDesign 'stacking' ''))；$((@(Convert-ToArray (Get-Value $palletDesign 'notes')) -join '；'))"
        )
    }

    Add-Heading '5 库容与货位设计' 1
    Add-Paragraphs (Get-Value $narrative 'capacity_design')
    $inventory = Get-Value $model 'inventory'
    $recommendedId = [string](Get-Value $model 'recommended_alternative' '')
    $recommended = @(Convert-ToArray (Get-Value $model 'alternatives')) | Where-Object { [string](Get-Value $_ 'id' '') -eq $recommendedId } | Select-Object -First 1
    Add-DataTable -Caption '库容计算与方案比较' -Headers @('指标', '数值') -Rows @(
        "当前峰值库存|$([string](Get-Value $inventory 'peak_pallets' '')) 托",
        "未来增长预留|$(Format-Number ((Get-Number $inventory 'growth_rate') * 100) 1)%",
        "最大占用率目标|$(Format-Number ((Get-Number $inventory 'occupancy_target') * 100) 1)%",
        "需求货位|$([string](Get-Value $inventory 'calculated_positions' '')) 个",
        "推荐方案货位|$([string](Get-Value $recommended 'positions' '')) 个",
        "货位余量|$((Get-Number $recommended 'positions') - (Get-Number $inventory 'calculated_positions')) 个",
        "计算依据|$([string](Get-Value $inventory 'position_basis' ''))"
    )

    Add-Heading '6 吞吐能力与瓶颈分析' 1
    Add-Paragraphs (Get-Value $narrative 'throughput_design')
    $throughput = Get-Value $model 'throughput'
    $requiredRate = [Math]::Max(
        (Get-Number $throughput 'inbound_peak_per_hour'),
        [Math]::Max(
            (Get-Number $throughput 'outbound_peak_per_hour'),
            ((Get-Number $throughput 'inbound_peak_per_hour') + (Get-Number $throughput 'outbound_peak_per_hour')) * (Get-Number $throughput 'simultaneous_factor')
        )
    ) * (1 + (Get-Number $throughput 'design_margin'))
    $cycle = Get-Number $recommended 'cycle_time_s'
    $cycleType = [string](Get-Value $recommended 'cycle_type' 'single')
    $palletsPerCycle = if ($cycleType -eq 'dual') { Get-Number $recommended 'pallets_per_cycle' 2 } else { Get-Number $recommended 'pallets_per_cycle' 1 }
    $singleCapacity = if ($cycle -gt 0) { 3600 / $cycle * $palletsPerCycle * (Get-Number $recommended 'handling_efficiency') * (Get-Number $throughput 'availability') } else { 0 }
    $totalCapacity = $singleCapacity * (Get-Number $recommended 'stacker_cranes')
    Add-DataTable -Caption '吞吐能力核算' -Headers @('计算项', '结果', '说明') -Rows @(
        "入库峰值|$([string](Get-Value $throughput 'inbound_peak_per_hour' '')) 托/小时|甲方输入",
        "出库峰值|$([string](Get-Value $throughput 'outbound_peak_per_hour' '')) 托/小时|甲方输入",
        "同时作业系数|$([string](Get-Value $throughput 'simultaneous_factor' ''))|共享资源组合计算假设",
        "设计余量|$(Format-Number ((Get-Number $throughput 'design_margin') * 100) 0)%|峰值能力要求",
        "综合设计率|$(Format-Number $requiredRate 2) 托/小时|peak(入库, 出库, 入库+出库×同时系数) × (1+余量)",
        "循环类型|$([string](Get-Value $recommended 'cycle_type' 'single')) × $([string](Get-Value $recommended 'pallets_per_cycle' 1)) 托/循环|单循环单托，复合循环一存一取按 2 托/循环",
        "单台设备能力|$(Format-Number $singleCapacity 2) 托/小时|3600÷周期×每循环托盘数×处理效率×可用性",
        "推荐设备合计能力|$(Format-Number $totalCapacity 2) 托/小时|$([string](Get-Value $recommended 'stacker_cranes' '')) 台堆垛机",
        "吞吐余量|$(Format-Number ($totalCapacity - $requiredRate) 2) 托/小时|设备能力减综合设计率"
    )
    if ((Get-Value $throughput 'acceptance')) {
        Add-Heading '6.1 性能验收场景' 2
        Add-Bullets (Get-Value $throughput 'acceptance')
    }

    Add-Heading '7 系统方案比较与设备选型' 1
    Add-Paragraphs (Get-Value $narrative 'solution_selection')
    $alternativeRows = @()
    foreach ($alternative in @(Convert-ToArray (Get-Value $model 'alternatives'))) {
        $alternativeRows += "$([string](Get-Value $alternative 'id' ''))|$([string](Get-Value $alternative 'name' ''))|$([string](Get-Value $alternative 'positions' ''))|$([string](Get-Value $alternative 'stacker_cranes' ''))|$(Format-Money (Get-Value $alternative 'capex_cny'))|$([string](Get-Value $alternative 'score' ''))|$([string](Get-Value $alternative 'selection' ''))"
    }
    Add-DataTable -Caption '候选方案定量比较' -Headers @('编号', '方案', '货位', '堆垛机', '规划投资', '评分', '结论') -Rows $alternativeRows
    $craneSelection = Get-Value $model 'stacker_crane_selection' $null
    $craneCandidates = @()
    if ($null -ne $craneSelection) {
        $craneCandidates = @(Convert-ToArray (Get-Value $craneSelection 'candidates'))
    }
    if ($craneCandidates.Count -gt 0) {
        Add-Heading '7.1 堆垛机型号比选与电机配置' 2
        $craneRows = @()
        foreach ($candidate in $craneCandidates) {
            $craneRows += "$([string](Get-Value $candidate 'id' ''))|$([string](Get-Value $candidate 'model' ''))|$([string](Get-Value $candidate 'configuration' ''))|$([string](Get-Value $candidate 'rated_load_kg' '')) kg / $([string](Get-Value $candidate 'max_lift_height_m' '')) m|$([string](Get-Value $candidate 'cycle_time_s' '')) s / $([string](Get-Value $candidate 'single_capacity_per_hour' '')) 托/小时|$((@(Convert-ToArray (Get-Value $candidate 'pros')) -join '；'))|$((@(Convert-ToArray (Get-Value $candidate 'cons')) -join '；'))"
        }
        Add-DataTable -Caption '候选堆垛机型号/配置比较' -Headers @('编号', '型号/配置', '形式', '额定载荷/提升', '参考周期/单机能力', '优点', '缺点') -Rows $craneRows
        $selectedCraneId = [string](Get-Value $craneSelection 'selected_id' '')
        $selectedCraneModel = [string](Get-Value $craneSelection 'selected_model' '')
        if (-not [string]::IsNullOrWhiteSpace($selectedCraneId)) {
            Add-ParagraphText -Text ("甲方选定堆垛机：$selectedCraneId $selectedCraneModel。电机供货范围：" + [string](Get-Value $craneSelection 'motor_supply' '待确认') + "。候选参数须在采购技术协议中由厂家样本复核。")
        }
        else {
            Add-ParagraphText -Text '堆垛机型号尚待甲方在候选配置中选择，选定后再冻结设备清单与投资。'
        }
        $motorTableRows = @()
        $engineeringForCrane = Get-Value $model 'engineering_checks' $null
        if ($null -ne $engineeringForCrane) {
            $motorNode = Get-Value $engineeringForCrane 'motors'
            foreach ($motor in @(Convert-ToArray (Get-Value $motorNode 'items'))) {
                $motorTableRows += "$([string](Get-Value $motor 'axis' ''))|$([string](Get-Value $motor 'required_power_kw' '')) kW|$([string](Get-Value $motor 'selected_power_kw' '')) kW|$([string](Get-Value $motor 'motor_type' ''))|$([string](Get-Value $motor 'note' ''))"
            }
        }
        if ($motorTableRows.Count -gt 0) {
            Add-DataTable -Caption '堆垛机电机选型（堆垛机不含电机时）' -Headers @('机构', '计算需求功率', '选用功率', '电机类型', '计算依据') -Rows $motorTableRows
        }
        Add-Heading '7.2 推荐设备配置' 2
    }
    else {
        Add-Heading '7.1 推荐设备配置' 2
    }
    Add-Paragraphs (Get-Value $narrative 'equipment_design')
    $equipmentRows = @()
    foreach ($equipment in @(Convert-ToArray (Get-Value $model 'equipment'))) {
        $equipmentRows += "$([string](Get-Value $equipment 'name' ''))|$([string](Get-Value $equipment 'specification' ''))|$([string](Get-Value $equipment 'quantity' ''))|$([string](Get-Value $equipment 'capacity' ''))|$([string](Get-Value $equipment 'location' ''))"
    }
    Add-DataTable -Caption '主要设备配置' -Headers @('设备', '规格/功能', '数量', '关键能力', '安装位置') -Rows $equipmentRows

    Add-Heading '8 总体布局与物流流向' 1
    Add-Paragraphs (Get-Value $narrative 'layout_design')
    $script:selection.InlineShapes.AddPicture($layoutImage, $false, $true) | Out-Null
    $script:selection.EndKey(6) | Out-Null
    $script:selection.TypeParagraph()
    Add-FigureCaption '自动化立库总体布局示意'
    $areaRows = @()
    foreach ($area in @(Convert-ToArray (Get-Value (Get-Value $model 'layout') 'areas'))) {
        $areaRows += "$([string](Get-Value $area 'name' ''))|$([string](Get-Value $area 'x_m' ''))|$([string](Get-Value $area 'y_m' ''))|$([string](Get-Value $area 'width_m' ''))|$([string](Get-Value $area 'depth_m' ''))|$([string](Get-Value $area 'purpose' ''))"
    }
    Add-DataTable -Caption '主要功能区域与概念尺寸' -Headers @('区域', 'x/m', 'y/m', '宽/m', '深/m', '用途') -Rows $areaRows
    Add-Heading '8.1 设备接口与安装控制' 2
    $designInterface = Get-Value $model 'design_interface'
    $palletInterface = Get-Value $designInterface 'pallet_interface'
    $rackModule = Get-Value $designInterface 'rack_module'
    $stackerInterface = Get-Value $designInterface 'stacker'
    $conveyorInterface = Get-Value $designInterface 'conveyor'
    $civilInterface = Get-Value $designInterface 'civil'
    $site = Get-Value $model 'site'
    $rackEnvelope = (Get-Number $rackModule 'rack_height_m') + (Get-Number $rackModule 'roof_clearance_m')
    Add-DataTable -Caption '设备交接与安装控制参数' -Headers @('接口', '关键参数', '控制要求') -Rows @(
        "托盘接口|额定载荷 $([string](Get-Value $palletInterface 'rated_load_kg' '')) kg；进叉孔 $([string](Get-Value $palletInterface 'fork_opening_height_mm' '')) mm；$([string](Get-Value $palletInterface 'fork_direction' ''))|$([string](Get-Value $palletInterface 'sensor_detection' ''))",
        "货架货格|货位节距 $([string](Get-Value $rackModule 'bay_pitch_mm' '')) mm；层节距 $([string](Get-Value $rackModule 'level_pitch_mm' '')) mm|水平间隙 $([string](Get-Value $rackModule 'horizontal_clearance_mm' '')) mm；侧向间隙 $([string](Get-Value $rackModule 'side_clearance_mm' '')) mm；顶部间隙 $([string](Get-Value $rackModule 'top_clearance_mm' '')) mm",
        "货架总包络|货架最高点 $(Format-Number (Get-Number $rackModule 'rack_height_m') 2) m；屋面/检修净空 $(Format-Number (Get-Number $rackModule 'roof_clearance_m') 2) m|合计 $(Format-Number $rackEnvelope 2) m，场地净高 $(Format-Number (Get-Number $site 'clear_height_m') 2) m",
        "喷淋接口|喷淋管底净空 $([string](Get-Value $rackModule 'sprinkler_clearance_mm' '')) mm|由消防专业复核货架层高、管道和喷头布置",
        "堆垛机包络|额定载荷 $([string](Get-Value $stackerInterface 'rated_load_kg' '')) kg；提升高度 $([string](Get-Value $stackerInterface 'lift_height_m' '')) m；行走/提升/货叉 $([string](Get-Value $stackerInterface 'travel_speed_m_per_min' ''))/$([string](Get-Value $stackerInterface 'lift_speed_m_per_min' ''))/$([string](Get-Value $stackerInterface 'fork_speed_m_per_min' '')) m/min|巷道安全间隙 $([string](Get-Value $stackerInterface 'aisle_safety_clearance_mm' '')) mm；端部车挡间距 $([string](Get-Value $stackerInterface 'end_stop_clearance_mm' '')) mm",
        "输送接口|输送面高 $([string](Get-Value $conveyorInterface 'surface_height_mm' '')) mm；速度 $([string](Get-Value $conveyorInterface 'speed_m_per_min' '')) m/min；额定载荷 $([string](Get-Value $conveyorInterface 'rated_load_kg' '')) kg|节点能力不低于 $([string](Get-Value $conveyorInterface 'capacity_per_hour' '')) 托/小时；链条数量 $([string](Get-Value $conveyorInterface 'chain_count' ''))",
        "土建平整度|$([string](Get-Value $civilInterface 'floor_flatness' ''))|由地坪和货架专业确认安装基准",
        "土建沉降|$([string](Get-Value $civilInterface 'settlement_limit' ''))|由结构专业校核",
        "基础移交|$([string](Get-Value $civilInterface 'foundation_interface' ''))|安装前完成预埋、找平和会签"
    )
    $drawingNotes = @(Convert-ToArray (Get-Value $designInterface 'drawing_notes'))
    if ($drawingNotes.Count -gt 0) {
        Add-Heading '8.2 图纸发布要求' 2
        Add-Bullets $drawingNotes
    }
    Add-Heading '8.3 主要物流方向' 2
    $flowRows = @()
    foreach ($flow in @(Convert-ToArray (Get-Value (Get-Value $model 'layout') 'flows'))) {
        $flowRows += "$([string](Get-Value $flow 'name' ''))|$([string](Get-Value $flow 'from' ''))|$([string](Get-Value $flow 'to' ''))|$([string](Get-Value $flow 'direction' ''))"
    }
    Add-DataTable -Caption '主要物流方向' -Headers @('流程', '起点', '终点', '方向') -Rows $flowRows

    Add-Heading '9 作业流程与人员组织' 1
    Add-Paragraphs (Get-Value $narrative 'process_design')
    $operations = Get-Value $model 'operations'
    Add-DataTable -Caption '主要作业规则' -Headers @('环节', '作业规则') -Rows @(
        "收货|$([string](Get-Value $operations 'receiving' ''))",
        "检验|$([string](Get-Value $operations 'inspection' ''))",
        "上架|$([string](Get-Value $operations 'putaway' ''))",
        "拣选|$([string](Get-Value $operations 'picking' ''))",
        "补货|$([string](Get-Value $operations 'replenishment' ''))",
        "发运|$([string](Get-Value $operations 'shipping' ''))",
        "退货|$([string](Get-Value $operations 'returns' ''))",
        "盘点|$([string](Get-Value $operations 'cycle_count' ''))",
        "异常|$([string](Get-Value $operations 'exceptions' ''))"
    )
    $staffingRows = @()
    foreach ($staff in @(Convert-ToArray (Get-Value $operations 'staffing'))) {
        $staffingRows += "$([string](Get-Value $staff 'role' ''))|$([string](Get-Value $staff 'headcount' ''))"
    }
    if ($staffingRows.Count -gt 0) {
        Add-DataTable -Caption '概念人员配置' -Headers @('岗位', '人数') -Rows $staffingRows
    }
    Add-ParagraphText -Text ("班次安排：" + [string](Get-Value $operations 'shifts' ''))

    Add-Heading '10 WMS/WCS 与信息系统' 1
    Add-Paragraphs (Get-Value $narrative 'software_design')
    $software = Get-Value $model 'software'
    Add-DataTable -Caption '系统职责与边界' -Headers @('系统', '职责') -Rows @(
        "WMS|$([string](Get-Value $software 'wms' ''))",
        "WCS|$([string](Get-Value $software 'wcs' ''))",
        "SCADA|$([string](Get-Value $software 'scada' ''))"
    )
    $interfaceRows = @()
    foreach ($interface in @(Convert-ToArray (Get-Value $software 'interfaces'))) {
        $interfaceRows += "$([string](Get-Value $interface 'from' ''))|$([string](Get-Value $interface 'to' ''))|$([string](Get-Value $interface 'content' ''))|$([string](Get-Value $interface 'status' ''))"
    }
    if ($interfaceRows.Count -gt 0) {
        Add-DataTable -Caption '信息系统接口清单' -Headers @('来源', '目标', '交换内容', '状态') -Rows $interfaceRows
    }
    Add-Heading '10.1 控制要求' 2
    Add-Bullets (Get-Value $software 'controls')

    Add-Heading '11 消防、安全与专业接口' 1
    Add-Paragraphs (Get-Value $narrative 'safety_design')
    $safety = Get-Value $model 'safety'
    Add-Heading '11.1 主要危险源与措施' 2
    Add-Bullets (Get-Value $safety 'hazards')
    Add-ParagraphText '对应控制措施：'
    Add-Bullets (Get-Value $safety 'controls')
    Add-Heading '11.2 专业接口' 2
    Add-Bullets (Get-Value $safety 'interfaces')
    Add-ParagraphText -Text ([string](Get-Value $safety 'compliance_note' ''))

    Add-Heading '12 实施计划、投资与效益' 1
    Add-Paragraphs (Get-Value $narrative 'implementation')
    $scheduleRows = @()
    foreach ($phase in @(Convert-ToArray (Get-Value $model 'schedule'))) {
        $scheduleRows += "$([string](Get-Value $phase 'phase' ''))|$([string](Get-Value $phase 'duration_weeks' ''))|$([string](Get-Value $phase 'deliverables' ''))|$([string](Get-Value $phase 'dependency' ''))"
    }
    Add-DataTable -Caption '概念实施计划' -Headers @('阶段', '周数', '交付物', '前置条件') -Rows $scheduleRows
    Add-Heading '12.1 投资与运营' 2
    Add-Paragraphs (Get-Value $narrative 'investment')
    $investment = Get-Value $model 'investment'
    $investmentRows = @()
    foreach ($capital in @(Convert-ToArray (Get-Value $investment 'capital_items'))) {
        $investmentRows += "$([string](Get-Value $capital 'item' ''))|$(Format-Money (Get-Value $capital 'amount_cny'))|$([string](Get-Value $capital 'note' ''))"
    }
    Add-DataTable -Caption '规划投资构成' -Headers @('项目', '估算金额', '说明') -Rows $investmentRows
    Add-ParagraphText -Text ("规划总投资：" + (Format-Money (Get-Value $investment 'capex_cny')) + "；年运营成本估算：" + (Format-Money (Get-Value $investment 'opex_annual_cny')) + "。")
    Add-ParagraphText -Text ([string](Get-Value $investment 'estimate_note' ''))
    Add-ParagraphText -Text ([string](Get-Value $investment 'benefit_note' ''))

    Add-Heading '13 性能验收、风险与待确认事项' 1
    Add-Paragraphs (Get-Value $narrative 'acceptance')
    Add-Heading '13.1 风险管理' 2
    Add-Paragraphs (Get-Value $narrative 'risk_management')
    $riskRows = @()
    foreach ($risk in @(Convert-ToArray (Get-Value $model 'risks'))) {
        $riskRows += "$([string](Get-Value $risk 'id' ''))|$([string](Get-Value $risk 'risk' ''))|$([string](Get-Value $risk 'probability' ''))|$([string](Get-Value $risk 'impact' ''))|$([string](Get-Value $risk 'mitigation' ''))"
    }
    Add-DataTable -Caption '主要风险与应对' -Headers @('编号', '风险', '概率', '影响', '应对措施') -Rows $riskRows
    Add-Heading '13.2 待确认事项' 2
    $openRows = @()
    foreach ($issue in @(Convert-ToArray (Get-Value $model 'open_issues'))) {
        $openRows += "$([string](Get-Value $issue 'id' ''))|$([string](Get-Value $issue 'issue' ''))|$([string](Get-Value $issue 'owner' ''))|$([string](Get-Value $issue 'due' ''))|$([string](Get-Value $issue 'impact' ''))"
    }
    Add-DataTable -Caption '开放问题清单' -Headers @('编号', '事项', '责任方', '截止节点', '影响') -Rows $openRows

    Add-PageBreak
    Add-Heading '附录 A 关键计算书' 1
    $peakPallets = Get-Number $inventory 'peak_pallets'
    $growthRate = Get-Number $inventory 'growth_rate'
    $occupancyTarget = Get-Number $inventory 'occupancy_target'
    $designInventory = $peakPallets * (1 + $growthRate)
    $recommendedPositions = Get-Number $recommended 'positions'
    $recommendedRackRows = Get-Number $recommended 'rack_rows'
    $recommendedBays = Get-Number $recommended 'bays_per_row'
    $recommendedLevels = Get-Number $recommended 'levels'
    $inboundPeak = Get-Number $throughput 'inbound_peak_per_hour'
    $outboundPeak = Get-Number $throughput 'outbound_peak_per_hour'
    $simultaneousFactor = Get-Number $throughput 'simultaneous_factor'
    $designMargin = Get-Number $throughput 'design_margin'
    $craneCount = Get-Number $recommended 'stacker_cranes'
    $pickingLines = Get-Number $throughput 'picking_lines_peak_per_hour'
    $lineSeconds = Get-Number $throughput 'line_processing_seconds'
    $stationUtilization = Get-Number $throughput 'station_utilization' 0.85
    $pickingTheory = if ($pickingLines -gt 0 -and $lineSeconds -gt 0) { $pickingLines * $lineSeconds / 3600 } else { 0 }
    $pickingRequired = if ($pickingTheory -gt 0 -and $stationUtilization -gt 0) { [Math]::Ceiling($pickingTheory / $stationUtilization) } else { 0 }
    Add-DataTable -Caption '货位计算' -Headers @('步骤', '公式', '结果') -Rows @(
        "设计库存|$(Format-Number $peakPallets) × (1 + $(Format-Number ($growthRate * 100) 1)%)|$(Format-Number $designInventory 2) 托",
        "需求货位|$(Format-Number $designInventory 2) ÷ $(Format-Number ($occupancyTarget * 100) 1)%，向上取整|$([string](Get-Value $inventory 'calculated_positions' '')) 个",
        "推荐货位|$(Format-Number $recommendedRackRows) 排 × $(Format-Number $recommendedBays) 单元 × $(Format-Number (Get-Number $recommended 'pallets_per_bay' 1)) 托/单元 × $(Format-Number $recommendedLevels) 层|$(Format-Number $recommendedPositions) 个",
        "货位余量|方案货位 - 需求货位|$(Format-Number ($recommendedPositions - (Get-Number $inventory 'calculated_positions'))) 个"
    )
    Add-DataTable -Caption '吞吐计算' -Headers @('步骤', '公式', '结果') -Rows @(
        "组合未加余量|max($(Format-Number $inboundPeak), $(Format-Number $outboundPeak), ($(Format-Number $inboundPeak)+$(Format-Number $outboundPeak))×$(Format-Number $simultaneousFactor 2))|$(Format-Number ($requiredRate / (1 + $designMargin)) 2) 托/小时",
        "综合设计率|组合值 × (1+$(Format-Number ($designMargin * 100) 0)%)|$(Format-Number $requiredRate 2) 托/小时",
        "单台能力|3600÷$(Format-Number $cycle 0)×$(Format-Number $palletsPerCycle 0) 托/循环×$(Format-Number ((Get-Number $recommended 'handling_efficiency') * 100) 0)%×$(Format-Number ((Get-Number $throughput 'availability') * 100) 0)%|$(Format-Number $singleCapacity 2) 托/小时",
        "设备合计|单台能力×$(Format-Number $craneCount)|$(Format-Number $totalCapacity 2) 托/小时"
    )
    if ($pickingTheory -gt 0) {
        Add-DataTable -Caption '拣选站能力' -Headers @('步骤', '公式', '结果') -Rows @(
            "理论需求|$(Format-Number $pickingLines)×$(Format-Number $lineSeconds)÷3600|$(Format-Number $pickingTheory 2) 站",
            "考虑站台利用率|$(Format-Number $pickingTheory 2)÷$(Format-Number ($stationUtilization * 100) 0)%|$(Format-Number ($pickingTheory / $stationUtilization) 2)，向上取整为 $pickingRequired 站"
        )
    }
    $engineeringChecks = Get-Value $model 'engineering_checks' $null
    if ($null -ne $engineeringChecks) {
        $depthCheck = Get-Value $engineeringChecks 'depth' $null
        if ($null -ne $depthCheck) {
            $depthRows = @()
            foreach ($item in @(Convert-ToArray (Get-Value $depthCheck 'checks'))) {
                $depthRows += "$([string](Get-Value $item 'item' ''))|$([string](Get-Value $item 'formula' ''))|$([string](Get-Value $item 'requirement' ''))|$([string](Get-Value $item 'actual' ''))|$([string](Get-Value $item 'result' ''))"
            }
            if ($depthRows.Count -gt 0) {
                Add-DataTable -Caption '货物进深与货叉校核' -Headers @('校核项', '公式', '要求', '实际', '结论') -Rows $depthRows
            }
        }
        $effCheck = Get-Value $engineeringChecks 'crane_efficiency' $null
        if ($null -ne $effCheck) {
            Add-DataTable -Caption '堆垛机效率计算' -Headers @('计算项', '结果', '说明') -Rows @(
                "周期时间|$([string](Get-Value $effCheck 'cycle_time_s' '')) s|$([string](Get-Value $effCheck 'cycle_source' ''))；$([string](Get-Value $effCheck 'cycle_type' 'single'))，每循环 $([string](Get-Value $effCheck 'pallets_per_cycle' 1)) 托",
                "运动学参考周期|$(Format-Number (Get-Number $effCheck 'kinematic_reference_s') 1) s|$([string](Get-Value $effCheck 'kinematic_note' ''))",
                "理论循环能力|$(Format-Number (Get-Number $effCheck 'gross_per_hour') 2) 托/小时|3600 ÷ 周期 × 每循环托盘数",
                "单机有效能力|$(Format-Number (Get-Number $effCheck 'single_capacity_per_hour') 2) 托/小时|理论能力 × 处理效率 $(Format-Number ((Get-Number $effCheck 'handling_efficiency') * 100) 0)% × 可用性 $(Format-Number ((Get-Number $effCheck 'availability') * 100) 0)%",
                "设备合计能力|$(Format-Number (Get-Number $effCheck 'total_capacity_per_hour') 2) 托/小时|单机能力 × $(Format-Number (Get-Number $effCheck 'crane_count') 0) 台",
                "N-1 降级能力|$(Format-Number (Get-Number $effCheck 'n_minus_1_capacity_per_hour') 2) 托/小时|需求 $(Format-Number (Get-Number $effCheck 'n_minus_1_required_per_hour') 2) 托/小时；$([string](Get-Value $effCheck 'n_minus_1_status' ''))",
                "需求与利用率|需求 $(Format-Number (Get-Number $effCheck 'required_rate_per_hour') 2) 托/小时；利用率 $(Format-Number ((Get-Number $effCheck 'utilization') * 100) 1)%；余量 $(Format-Number ((Get-Number $effCheck 'surplus_ratio') * 100) 1)%|$([string](Get-Value $effCheck 'status' ''))"
            )
        }
        $motorCheck = Get-Value $engineeringChecks 'motors' $null
        if ($null -ne $motorCheck) {
            $motorAppendixRows = @()
            foreach ($motor in @(Convert-ToArray (Get-Value $motorCheck 'items'))) {
                $motorAppendixRows += "$([string](Get-Value $motor 'axis' ''))|$([string](Get-Value $motor 'formula' ''))|$(Format-Number (Get-Number $motor 'required_power_kw') 2) kW|$(Format-Number (Get-Number $motor 'selected_power_kw') 2) kW|$([string](Get-Value $motor 'motor_type' ''))"
            }
            if ($motorAppendixRows.Count -gt 0) {
                Add-DataTable -Caption '堆垛机电机功率计算' -Headers @('机构', '公式', '需求功率', '选用功率', '电机类型') -Rows $motorAppendixRows
            }
        }
        $mechCheck = Get-Value $engineeringChecks 'mechanical' $null
        if ($null -ne $mechCheck) {
            $mechRows = @()
            $beamCheck = Get-Value $mechCheck 'rack_beam' $null
            if ($null -ne $beamCheck) {
                $mechRows += "货架横梁|应力 $(Format-Number (Get-Number $beamCheck 'stress_mpa') 2) MPa / $(Format-Number (Get-Number $beamCheck 'allowable_stress_mpa') 0) MPa；挠度 $(Format-Number (Get-Number $beamCheck 'deflection_mm') 2) / $(Format-Number (Get-Number $beamCheck 'deflection_limit_mm') 1) mm|$(Format-Number ((Get-Number $beamCheck 'utilization') * 100) 0)%|$([string](Get-Value $beamCheck 'result' ''))"
            }
            $uprightCheck = Get-Value $mechCheck 'rack_upright' $null
            if ($null -ne $uprightCheck) {
                $mechRows += "货架立柱|轴力 $(Format-Number (Get-Number $uprightCheck 'axial_load_kn') 1) kN / 许用 $(Format-Number (Get-Number $uprightCheck 'allowable_load_kn') 1) kN|$(Format-Number ((Get-Number $uprightCheck 'utilization') * 100) 0)%|$([string](Get-Value $uprightCheck 'result' ''))"
            }
            $mastCheck = Get-Value $mechCheck 'stacker_mast' $null
            if ($null -ne $mastCheck) {
                $mechRows += "堆垛机立柱|应力 $(Format-Number (Get-Number $mastCheck 'stress_mpa') 2) MPa / $(Format-Number (Get-Number $mastCheck 'allowable_stress_mpa') 0) MPa；导向约束弯矩 $(Format-Number (Get-Number $mastCheck 'base_moment_knm') 2) kN·m|$(Format-Number ((Get-Number $mastCheck 'utilization') * 100) 0)%|$([string](Get-Value $mastCheck 'result' ''))"
            }
            if ($mechRows.Count -gt 0) {
                Add-DataTable -Caption '货架与堆垛机力学校核' -Headers @('对象', '计算结果/限值', '利用率', '结论') -Rows $mechRows
                Add-ParagraphText -Text ([string](Get-Value $mechCheck 'note' ''))
            }
        }
    }

    Add-Heading '附录 B 设备清单' 1
    Add-DataTable -Caption '设备配置依据' -Headers @('设备', '规格/功能', '数量', '关键能力', '安装位置') -Rows $equipmentRows

    Add-Heading '附录 C 甲方需求追溯表' 1
    Add-DataTable -Caption '需求—设计—验收追踪' -Headers @('编号', '来源', '甲方要求', '设计响应', '验收方式', '状态') -Rows @(
        foreach ($requirement in @(Convert-ToArray (Get-Value $model 'requirements'))) {
            "$([string](Get-Value $requirement 'id' ''))|$([string](Get-Value $requirement 'source' ''))|$([string](Get-Value $requirement 'requirement' ''))|$([string](Get-Value $requirement 'design_response' ''))|$([string](Get-Value $requirement 'acceptance' ''))|$([string](Get-Value $requirement 'status' ''))"
        }
    )

    Add-Heading '附录 D 设计假设' 1
    Add-Bullets (Get-Value $model 'assumptions')

    try {
        $toc.Update()
    }
    catch {
        Write-Warning "目录自动更新失败，Word 打开后可按 F9 更新：$($_.Exception.Message)"
    }
    foreach ($field in $document.Fields) {
        try { [void]$field.Update() } catch {}
    }
    $document.Repaginate()
    $document.SaveAs2($OutputPath, 16)
    $pageCount = $document.ComputeStatistics(2)
    $wordCount = $document.ComputeStatistics(0)
    $tableCount = $document.Tables.Count
    $document.Close(0)
    $document = $null
    $word.Quit()
    $word = $null

    $checkWord = New-Object -ComObject Word.Application
    $checkWord.Visible = $false
    $checkWord.DisplayAlerts = 0
    $checkDocument = $checkWord.Documents.Open($OutputPath, $false, $true, $false)
    $checkText = [string]$checkDocument.Content.Text
    if ($checkText -match '(?i)\bTODO\b|\bTBD\b|未填写|待补充') {
        throw '生成文件包含未完成占位内容。'
    }
    if ($checkDocument.Tables.Count -lt 10) {
        throw '生成文件的表格数量异常，结构检查未通过。'
    }
    $verifiedPages = $checkDocument.ComputeStatistics(2)
    $checkDocument.Close(0)
    $checkDocument = $null
    $checkWord.Quit()
    $checkWord = $null

    [PSCustomObject]@{
        Output = $OutputPath
        Pages = $verifiedPages
        Words = $wordCount
        Tables = $tableCount
        Figures = 1
        DesignValidation = '通过'
        WordReopenValidation = '通过'
    } | Format-List
}
finally {
    if ($null -ne $checkDocument) {
        try { $checkDocument.Close(0) } catch {}
    }
    if ($null -ne $checkWord) {
        try { $checkWord.Quit() } catch {}
    }
    if ($null -ne $document) {
        try { $document.Close(0) } catch {}
    }
    if ($null -ne $word) {
        try { $word.Quit() } catch {}
    }
    Release-ComObject $checkDocument
    Release-ComObject $checkWord
    Release-ComObject $document
    Release-ComObject $word

    if ([IO.Directory]::Exists($tempDirectory)) {
        $resolvedTemp = [IO.Path]::GetFullPath($tempDirectory)
        $tempLeaf = Split-Path -Leaf $resolvedTemp
        if ($resolvedTemp.StartsWith($tempRoot, [StringComparison]::OrdinalIgnoreCase) -and $tempLeaf.StartsWith('automated-warehouse-delivery-')) {
            Remove-Item -LiteralPath $resolvedTemp -Recurse -Force
        }
    }
}
