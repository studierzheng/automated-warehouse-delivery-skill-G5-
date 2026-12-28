[CmdletBinding()]
param(
    [string]$DocxPath
)

$ErrorActionPreference = 'Stop'
$skillDirectory = Split-Path -Parent $PSScriptRoot
$extractor = Join-Path $skillDirectory 'scripts\extract-requirements.ps1'
$requirementMarkdown = Join-Path $PSScriptRoot 'complete-requirement.md'
$tempRoot = Join-Path $PSScriptRoot '.tmp'
[void][IO.Directory]::CreateDirectory($tempRoot)
$tempDirectory = Join-Path $tempRoot ('extraction-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($tempDirectory)
$pdfPath = Join-Path $tempDirectory 'requirement.pdf'
$pdfTextPath = Join-Path $tempDirectory 'pdf-text.txt'
$passed = 0
$failed = 0

function Assert-True {
    param(
        [string]$Name,
        [bool]$Condition,
        [string]$Detail = ''
    )
    if ($Condition) {
        $script:passed++
        Write-Host "PASS  $Name"
    }
    else {
        $script:failed++
        Write-Host "FAIL  $Name"
        if (-not [string]::IsNullOrWhiteSpace($Detail)) {
            Write-Host $Detail
        }
    }
}

try {
    if ([string]::IsNullOrWhiteSpace($DocxPath)) {
        $generated = Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'generated') -Filter '*.docx' -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($generated) {
            $DocxPath = $generated.FullName
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($DocxPath) -and (Test-Path -LiteralPath $DocxPath)) {
        $docxTextPath = Join-Path $tempDirectory 'docx-text.txt'
        $docxOutput = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $extractor -InputPath (Resolve-Path $DocxPath).Path -OutputPath $docxTextPath 2>&1
        $docxOk = $LASTEXITCODE -eq 0 -and [IO.File]::Exists($docxTextPath) -and ([IO.File]::ReadAllText($docxTextPath, [Text.Encoding]::UTF8).Length -gt 100)
        Assert-True -Name 'Word 需求书或交付书可提取' -Condition $docxOk -Detail ($docxOutput -join [Environment]::NewLine)
    }
    else {
        Write-Host 'SKIP  未提供 DOCX 样本'
    }

    $edgeCandidates = @(
        'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',
        'C:\Program Files\Microsoft\Edge\Application\msedge.exe'
    )
    $edge = $edgeCandidates | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if ($edge) {
        $text = [IO.File]::ReadAllText($requirementMarkdown, [Text.Encoding]::UTF8)
        $encoded = [Net.WebUtility]::HtmlEncode($text).Replace("`r`n", "`n").Replace("`n", '<br>')
        $htmlPath = Join-Path $tempDirectory 'requirement.html'
        [IO.File]::WriteAllText(
            $htmlPath,
            "<html><meta charset='utf-8'><body><pre style='white-space:pre-wrap;font-family:Microsoft YaHei;font-size:14px'>$encoded</pre></body></html>",
            (New-Object Text.UTF8Encoding($false))
        )
        $arguments = @('--headless', '--disable-gpu', '--no-pdf-header-footer', "--print-to-pdf=$pdfPath", ([Uri]::new($htmlPath).AbsoluteUri))
        $edgeProcess = Start-Process -FilePath $edge -ArgumentList $arguments -Wait -PassThru -WindowStyle Hidden
        $pdfCreated = $edgeProcess.ExitCode -eq 0 -and [IO.File]::Exists($pdfPath)

        $pdfOutput = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $extractor -InputPath $pdfPath -OutputPath $pdfTextPath 2>&1
        $pdfOk = $pdfCreated -and $LASTEXITCODE -eq 0 -and [IO.File]::Exists($pdfTextPath) -and ([IO.File]::ReadAllText($pdfTextPath, [Text.Encoding]::UTF8).Length -gt 100)
        Assert-True -Name '文本型 PDF 需求书可提取' -Condition $pdfOk -Detail ($pdfOutput -join [Environment]::NewLine)
    }
    else {
        Write-Host 'SKIP  未找到 Microsoft Edge，无法生成 PDF 测试样本'
    }
}
finally {
    $root = [IO.Path]::GetFullPath($tempRoot)
    $resolved = [IO.Path]::GetFullPath($tempDirectory)
    if ($resolved.StartsWith($root, [StringComparison]::OrdinalIgnoreCase) -and (Split-Path -Leaf $resolved).StartsWith('extraction-')) {
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}

[PSCustomObject]@{
    Passed = $passed
    Failed = $failed
} | Format-List

if ($failed -gt 0) {
    exit 1
}
