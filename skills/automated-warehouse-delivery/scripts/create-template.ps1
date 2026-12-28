[CmdletBinding()]
param(
    [string]$OutputPath,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
$skillDirectory = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $skillDirectory 'assets\project-delivery-template.docx'
}
$OutputPath = [IO.Path]::GetFullPath($OutputPath)
$parent = [IO.Path]::GetDirectoryName($OutputPath)
if (-not [IO.Directory]::Exists($parent)) {
    [void][IO.Directory]::CreateDirectory($parent)
}
if ([IO.File]::Exists($OutputPath) -and -not $Force) {
    throw "模板已存在：$OutputPath。使用 -Force 覆盖。"
}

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

$word = $null
$document = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $document = $word.Documents.Add()
    $document.PageSetup.PaperSize = 7
    $document.PageSetup.Orientation = 0
    $document.PageSetup.TopMargin = 70
    $document.PageSetup.BottomMargin = 65
    $document.PageSetup.LeftMargin = 76
    $document.PageSetup.RightMargin = 68
    $document.PageSetup.HeaderDistance = 35
    $document.PageSetup.FooterDistance = 32

    $normal = $document.Styles.Item(-1)
    $normal.Font.Name = '宋体'
    $normal.Font.NameFarEast = '宋体'
    $normal.Font.NameAscii = 'Times New Roman'
    $normal.Font.Size = 10.5
    $normal.ParagraphFormat.SpaceAfter = 4
    $normal.ParagraphFormat.LineSpacingRule = 5
    $normal.ParagraphFormat.LineSpacing = 16

    $heading1 = $document.Styles.Item(-2)
    $heading1.Font.Name = '黑体'
    $heading1.Font.NameFarEast = '黑体'
    $heading1.Font.Size = 16
    $heading1.Font.Bold = $true
    $heading1.Font.Color = 1973790
    $heading1.ParagraphFormat.SpaceBefore = 12
    $heading1.ParagraphFormat.SpaceAfter = 8
    $heading1.ParagraphFormat.KeepWithNext = $true

    $heading2 = $document.Styles.Item(-3)
    $heading2.Font.Name = '黑体'
    $heading2.Font.NameFarEast = '黑体'
    $heading2.Font.Size = 13
    $heading2.Font.Bold = $true
    $heading2.Font.Color = 1973790
    $heading2.ParagraphFormat.SpaceBefore = 8
    $heading2.ParagraphFormat.SpaceAfter = 5
    $heading2.ParagraphFormat.KeepWithNext = $true

    $heading3 = $document.Styles.Item(-4)
    $heading3.Font.Name = '黑体'
    $heading3.Font.NameFarEast = '黑体'
    $heading3.Font.Size = 11
    $heading3.Font.Bold = $true
    $heading3.Font.Color = 1973790
    $heading3.ParagraphFormat.SpaceBefore = 6
    $heading3.ParagraphFormat.SpaceAfter = 3
    $heading3.ParagraphFormat.KeepWithNext = $true

    $document.Content.Text = '模板样式基线'
    if ([IO.File]::Exists($OutputPath)) {
        [IO.File]::Delete($OutputPath)
    }
    $document.SaveAs2($OutputPath, 16)
    $document.Close(0)
    $document = $null

    [PSCustomObject]@{
        Template = $OutputPath
        SizeBytes = (Get-Item -LiteralPath $OutputPath).Length
    } | Format-List
}
finally {
    if ($null -ne $document) {
        try { $document.Close(0) } catch {}
    }
    if ($null -ne $word) {
        try { $word.Quit() } catch {}
    }
    Release-ComObject $document
    Release-ComObject $word
}
