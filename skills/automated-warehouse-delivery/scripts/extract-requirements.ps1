[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath
)

$ErrorActionPreference = 'Stop'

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

$source = (Resolve-Path -LiteralPath $InputPath).Path
$sourceItem = Get-Item -LiteralPath $source
if ($sourceItem.PSIsContainer) {
    throw "输入路径必须是文件，不能是文件夹：$source"
}

$output = [IO.Path]::GetFullPath($OutputPath)
if ([string]::Equals($source, $output, [StringComparison]::OrdinalIgnoreCase)) {
    throw "输出路径不能覆盖原始需求文件。"
}

$outputDirectory = [IO.Path]::GetDirectoryName($output)
if (-not [IO.Directory]::Exists($outputDirectory)) {
    [void][IO.Directory]::CreateDirectory($outputDirectory)
}

$extension = $sourceItem.Extension.ToLowerInvariant()
$textExtensions = @('.txt', '.md', '.csv', '.json')

if ($textExtensions -contains $extension) {
    $text = [IO.File]::ReadAllText($source, [Text.Encoding]::UTF8)
}
elseif ($extension -eq '.pdf') {
    $uv = Get-Command uv -ErrorAction SilentlyContinue
    if ($null -eq $uv) {
        throw 'PDF 输入需要 uv 或文本版需求。请将 PDF 另存为 Word/文本，或直接粘贴关键需求。'
    }
    $pdfExtractor = Join-Path $PSScriptRoot 'extract_pdf.py'
    & $uv.Source run --with 'pypdf>=5.0,<7.0' --python 3.12 python $pdfExtractor $source $output
    if ($LASTEXITCODE -ne 0) {
        throw 'PDF 文本提取失败。请确认文件包含文字层，或提供 Word、文本版或直接粘贴需求。'
    }
    return
}
elseif (@('.docx', '.doc') -contains $extension) {
    $word = $null
    $document = $null
    try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $document = $word.Documents.Open($source, $false, $true, $false)
        $text = [string]$document.Content.Text

        if ([string]::IsNullOrWhiteSpace($text) -or $text.Trim().Length -lt 20) {
            throw "文件未提取到足够的可读文字。若为扫描版 PDF，请提供文字版或手工输入关键需求。"
        }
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
}
else {
    throw "不支持的输入格式：$extension。支持 .docx、文本型 .pdf、.txt、.md、.csv 和 .json。"
}

[IO.File]::WriteAllText($output, $text.Trim(), (New-Object Text.UTF8Encoding($false)))

[PSCustomObject]@{
    Source = $source
    Output = $output
    Characters = $text.Length
    Extension = $extension
} | Format-List

