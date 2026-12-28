[CmdletBinding()]
param(
    [switch]$IncludeDocument,
    [switch]$IncludePalletDwg
)

$ErrorActionPreference = 'Stop'
$skillDirectory = Split-Path -Parent $PSScriptRoot
$validator = Join-Path $skillDirectory 'scripts\validate-design.ps1'
$extractor = Join-Path $skillDirectory 'scripts\extract-requirements.ps1'
$builder = Join-Path $skillDirectory 'scripts\build-delivery.ps1'
$craneSelector = Join-Path $skillDirectory 'scripts\select-stacker-crane.ps1'
$engineeringChecker = Join-Path $skillDirectory 'scripts\check-engineering.ps1'
$palletDrawer = Join-Path $skillDirectory 'scripts\draw-pallet-dwg.py'
$baseModelPath = Join-Path $PSScriptRoot 'design-model.json'
$tempRoot = Join-Path $PSScriptRoot '.tmp'
[void][IO.Directory]::CreateDirectory($tempRoot)
$tempDirectory = Join-Path $tempRoot ('run-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($tempDirectory)
$script:passed = 0
$script:failed = 0

function Invoke-Validation {
    param([string]$Path)
    $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $validator -ModelPath $Path 2>&1
    return [PSCustomObject]@{
        ExitCode = $LASTEXITCODE
        Output = ($output -join [Environment]::NewLine)
    }
}

function Get-DocxText {
    param([string]$Path)
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entry = $archive.Entries | Where-Object { $_.FullName -eq 'word/document.xml' } | Select-Object -First 1
        if ($null -eq $entry) { return '' }
        $reader = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
        try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
    }
    finally {
        $archive.Dispose()
    }
    $plain = $xml -replace '</w:p>', "`n"
    return ($plain -replace '<[^>]+>', '')
}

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
    $base = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json

    $validResult = Invoke-Validation $baseModelPath
    Assert-True -Name '完整模型通过设计要求校验' -Condition ($validResult.ExitCode -eq 0) -Detail $validResult.Output

    $positionConflict = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $positionConflict.alternatives[0].positions = 1000
    $positionPath = Join-Path $tempDirectory 'position-conflict.json'
    [IO.File]::WriteAllText($positionPath, ($positionConflict | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $positionResult = Invoke-Validation $positionPath
    Assert-True -Name '货位不足被拒绝' -Condition ($positionResult.ExitCode -ne 0 -and $positionResult.Output -match '货位不足') -Detail $positionResult.Output

    $throughputConflict = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $throughputConflict.alternatives[0].stacker_cranes = 1
    $throughputPath = Join-Path $tempDirectory 'throughput-conflict.json'
    [IO.File]::WriteAllText($throughputPath, ($throughputConflict | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $throughputResult = Invoke-Validation $throughputPath
    Assert-True -Name '堆垛机吞吐不足被拒绝' -Condition ($throughputResult.ExitCode -ne 0 -and $throughputResult.Output -match '吞吐不足') -Detail $throughputResult.Output

    $layoutConflict = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $layoutConflict.layout.areas[0].x_m = 95
    $layoutPath = Join-Path $tempDirectory 'layout-conflict.json'
    [IO.File]::WriteAllText($layoutPath, ($layoutConflict | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $layoutResult = Invoke-Validation $layoutPath
    Assert-True -Name '越界布局被拒绝' -Condition ($layoutResult.ExitCode -ne 0 -and $layoutResult.Output -match '超出场地边界') -Detail $layoutResult.Output

    $heightConflict = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $heightConflict.design_interface.rack_module.rack_height_m = 23
    $heightConflict.design_interface.rack_module.roof_clearance_m = 1.5
    $heightPath = Join-Path $tempDirectory 'height-conflict.json'
    [IO.File]::WriteAllText($heightPath, ($heightConflict | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $heightResult = Invoke-Validation $heightPath
    Assert-True -Name '货架设备包络超过净高被拒绝' -Condition ($heightResult.ExitCode -ne 0 -and $heightResult.Output -match '超过场地净高') -Detail $heightResult.Output

    $missingField = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $missingField.PSObject.Properties.Remove('site')
    $missingPath = Join-Path $tempDirectory 'missing-site.json'
    [IO.File]::WriteAllText($missingPath, ($missingField | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $missingResult = Invoke-Validation $missingPath
    Assert-True -Name '缺少关键模型字段被拒绝' -Condition ($missingResult.ExitCode -ne 0 -and $missingResult.Output -match 'site') -Detail $missingResult.Output

    $noPicking = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $noPicking.throughput.PSObject.Properties.Remove('picking_lines_peak_per_hour')
    $noPicking.throughput.PSObject.Properties.Remove('line_processing_seconds')
    foreach ($alternative in @($noPicking.alternatives)) {
        $alternative.picking_stations = 0
    }
    $noPickingPath = Join-Path $tempDirectory 'no-picking.json'
    [IO.File]::WriteAllText($noPickingPath, ($noPicking | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $noPickingResult = Invoke-Validation $noPickingPath
    Assert-True -Name '整托不拆零模型可不设拣选站' -Condition ($noPickingResult.ExitCode -eq 0) -Detail $noPickingResult.Output

    $partialPicking = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $partialPicking.throughput.PSObject.Properties.Remove('line_processing_seconds')
    $partialPickingPath = Join-Path $tempDirectory 'partial-picking.json'
    [IO.File]::WriteAllText($partialPickingPath, ($partialPicking | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $partialPickingResult = Invoke-Validation $partialPickingPath
    Assert-True -Name '拣选需求不完整被拒绝' -Condition ($partialPickingResult.ExitCode -ne 0 -and $partialPickingResult.Output -match '拣选需求不完整') -Detail $partialPickingResult.Output

    $flowConflict = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $flowConflict.layout.flows[0].from = '不存在的区域'
    $flowPath = Join-Path $tempDirectory 'flow-conflict.json'
    [IO.File]::WriteAllText($flowPath, ($flowConflict | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $flowResult = Invoke-Validation $flowPath
    Assert-True -Name '流程端点不是区域名称被拒绝' -Condition ($flowResult.ExitCode -ne 0 -and $flowResult.Output -match 'layout\.areas') -Detail $flowResult.Output

    $selectionReport = Join-Path $tempDirectory 'crane-selection.json'
    $selectionOutput = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $craneSelector -ModelPath $baseModelPath -OutputPath $selectionReport 2>&1
    $selectionOk = $LASTEXITCODE -eq 0 -and [IO.File]::Exists($selectionReport)
    $eligibleCount = 0
    if ($selectionOk) {
        $selectionData = [IO.File]::ReadAllText($selectionReport, [Text.Encoding]::UTF8) | ConvertFrom-Json
        $eligibleCount = @($selectionData.eligible).Count
    }
    Assert-True -Name '堆垛机候选筛选至少给出两个可选方案' -Condition ($selectionOk -and $eligibleCount -ge 2) -Detail ($selectionOutput -join [Environment]::NewLine)

    $engineeringResult = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $engineeringChecker -ModelPath $baseModelPath 2>&1
    Assert-True -Name '工程校核（进深/效率/电机/力学）通过' -Condition ($LASTEXITCODE -eq 0) -Detail ($engineeringResult -join [Environment]::NewLine)

    $missingMotor = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $missingMotor.stacker_crane_selection.motor_supply = ''
    $missingMotorPath = Join-Path $tempDirectory 'missing-motor-supply.json'
    [IO.File]::WriteAllText($missingMotorPath, ($missingMotor | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $missingMotorResult = Invoke-Validation $missingMotorPath
    Assert-True -Name '未填电机供货范围时按成套含电机默认通过' -Condition ($missingMotorResult.ExitCode -eq 0) -Detail $missingMotorResult.Output

    $rackOverflow = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $rackOverflow.alternatives[0].bays_per_row = 200
    $rackOverflow.alternatives[0].positions = 8 * 10 * 200 * 2
    $rackOverflowPath = Join-Path $tempDirectory 'rack-overflow.json'
    [IO.File]::WriteAllText($rackOverflowPath, ($rackOverflow | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $rackOverflowResult = Invoke-Validation $rackOverflowPath
    Assert-True -Name '货架长度排不进存储区被拒绝' -Condition ($rackOverflowResult.ExitCode -ne 0 -and $rackOverflowResult.Output -match '货架排不下') -Detail $rackOverflowResult.Output

    $aisleMismatch = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $aisleMismatch.alternatives[0].stacker_cranes = 3
    $aisleMismatchPath = Join-Path $tempDirectory 'aisle-mismatch.json'
    [IO.File]::WriteAllText($aisleMismatchPath, ($aisleMismatch | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $aisleMismatchResult = Invoke-Validation $aisleMismatchPath
    Assert-True -Name '堆垛机数量与巷道数不匹配被拒绝' -Condition ($aisleMismatchResult.ExitCode -ne 0 -and $aisleMismatchResult.Output -match '每条巷道需一台堆垛机') -Detail $aisleMismatchResult.Output

    $nMinus1Fail = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $nMinus1Fail.throughput | Add-Member -NotePropertyName 'n_minus_1_required_per_hour' -NotePropertyValue 200 -Force
    $nMinus1Path = Join-Path $tempDirectory 'n-minus-1-fail.json'
    [IO.File]::WriteAllText($nMinus1Path, ($nMinus1Fail | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $nMinus1Result = Invoke-Validation $nMinus1Path
    Assert-True -Name 'N-1 能力不足被拒绝' -Condition ($nMinus1Result.ExitCode -ne 0 -and $nMinus1Result.Output -match 'N-1 能力不足') -Detail $nMinus1Result.Output

    $weakConveyor = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $weakConveyor.design_interface.conveyor.capacity_per_hour = 100
    $weakConveyorPath = Join-Path $tempDirectory 'weak-conveyor.json'
    [IO.File]::WriteAllText($weakConveyorPath, ($weakConveyor | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $weakConveyorResult = Invoke-Validation $weakConveyorPath
    Assert-True -Name '输送能力低于设计率被拒绝' -Condition ($weakConveyorResult.ExitCode -ne 0 -and $weakConveyorResult.Output -match '输送系统能力不足') -Detail $weakConveyorResult.Output

    $failedEngineering = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $failedEngineering.engineering_checks.overall = '不通过'
    $failedEngineeringPath = Join-Path $tempDirectory 'failed-engineering.json'
    [IO.File]::WriteAllText($failedEngineeringPath, ($failedEngineering | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $failedEngineeringResult = Invoke-Validation $failedEngineeringPath
    Assert-True -Name '工程校核未通过被拒绝' -Condition ($failedEngineeringResult.ExitCode -ne 0 -and $failedEngineeringResult.Output -match 'engineering_checks') -Detail $failedEngineeringResult.Output

    $missingDirection = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $missingDirection.site.PSObject.Properties.Remove('inbound_side')
    $missingDirectionPath = Join-Path $tempDirectory 'missing-direction.json'
    [IO.File]::WriteAllText($missingDirectionPath, ($missingDirection | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $missingDirectionResult = Invoke-Validation $missingDirectionPath
    Assert-True -Name '未说明物流流向被拒绝' -Condition ($missingDirectionResult.ExitCode -ne 0 -and $missingDirectionResult.Output -match 'inbound_side') -Detail $missingDirectionResult.Output

    $missingFlows = [IO.File]::ReadAllText($baseModelPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $missingFlows.layout.flows = @()
    $missingFlowsPath = Join-Path $tempDirectory 'missing-flows.json'
    [IO.File]::WriteAllText($missingFlowsPath, ($missingFlows | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    $missingFlowsResult = Invoke-Validation $missingFlowsPath
    Assert-True -Name '缺少物流流程被拒绝' -Condition ($missingFlowsResult.ExitCode -ne 0 -and $missingFlowsResult.Output -match 'layout\.flows') -Detail $missingFlowsResult.Output

    $textOutput = Join-Path $tempDirectory 'complete-requirement.txt'
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $extractor -InputPath (Join-Path $PSScriptRoot 'complete-requirement.md') -OutputPath $textOutput *> $null
    $extractSucceeded = $LASTEXITCODE -eq 0 -and [IO.File]::Exists($textOutput)
    $extractedLength = if ($extractSucceeded) { [IO.File]::ReadAllText($textOutput, [Text.Encoding]::UTF8).Length } else { 0 }
    Assert-True -Name '文本需求可提取' -Condition ($extractSucceeded -and $extractedLength -gt 100)

    if ($IncludeDocument) {
        $documentOutput = Join-Path $tempDirectory '交付书测试.docx'
        $documentResult = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $builder -ModelPath $baseModelPath -OutputPath $documentOutput -Force 2>&1
        $documentSucceeded = $LASTEXITCODE -eq 0 -and [IO.File]::Exists($documentOutput)
        Assert-True -Name 'Word 交付书生成并通过复检' -Condition $documentSucceeded -Detail ($documentResult -join [Environment]::NewLine)

        if ($documentSucceeded) {
            $documentText = Get-DocxText $documentOutput
            Assert-True -Name '交付书场地净高取自模型' -Condition ($documentText -match '场地净高 24\.00 m' -and $documentText -notmatch '场地净高 0\.00 m') -Detail '未在生成文档中找到 场地净高 24.00 m'
            Assert-True -Name '有拣选需求时生成拣选站能力表' -Condition ($documentText -match '拣选站能力' -and $documentText -notmatch '拆零站') -Detail '未找到 拣选站能力 表标题'
            Assert-True -Name '交付书包含托盘设计与堆垛机选型表' -Condition ($documentText -match '托盘设计参数' -and $documentText -match '候选堆垛机型号/配置比较' -and $documentText -match '堆垛机电机选型') -Detail '未找到托盘设计/堆垛机候选/电机选型表'
            Assert-True -Name '交付书包含进深/效率/力学校核表' -Condition ($documentText -match '货物进深与货叉校核' -and $documentText -match '堆垛机效率计算' -and $documentText -match '货架与堆垛机力学校核' -and $documentText -match 'N-1 降级能力') -Detail '未找到工程校核附录表'

            $noPickingOutput = Join-Path $tempDirectory '交付书无拣选测试.docx'
            $noPickingDocResult = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $builder -ModelPath $noPickingPath -OutputPath $noPickingOutput -Force 2>&1
            $noPickingDocSucceeded = $LASTEXITCODE -eq 0 -and [IO.File]::Exists($noPickingOutput)
            if ($noPickingDocSucceeded) {
                $noPickingText = Get-DocxText $noPickingOutput
                Assert-True -Name '整托不拆零交付书不含拣选站能力表' -Condition ($noPickingText -notmatch '拣选站能力' -and $noPickingText -notmatch '拆零站') -Detail '生成文档不应出现 拣选站能力 表'
            }
            else {
                Assert-True -Name '整托不拆零交付书可生成' -Condition $false -Detail ($noPickingDocResult -join [Environment]::NewLine)
            }
        }
    }

    if ($IncludePalletDwg) {
        $pythonExe = $null
        $pythonPrefix = @()
        $candidates = @(
            @{ exe = 'py'; prefix = @('-3.14') },
            @{ exe = 'py'; prefix = @('-3') },
            @{ exe = 'python'; prefix = @() }
        )
        foreach ($candidate in $candidates) {
            try {
                $probe = & $candidate.exe @($candidate.prefix + @('-c', 'import win32com')) 2>$null
                if ($LASTEXITCODE -eq 0) {
                    $pythonExe = $candidate.exe
                    $pythonPrefix = $candidate.prefix
                    break
                }
            }
            catch {}
        }
        if ($null -eq $pythonExe) {
            Assert-True -Name '托盘 DWG 出图可用' -Condition $false -Detail '未找到安装 pywin32 的 Python 解释器。'
        }
        else {
            $dwgOutput = Join-Path $tempDirectory 'pallet-test.dwg'
            $dwgResult = & $pythonExe @($pythonPrefix + @($palletDrawer, '--model', $baseModelPath, '--output', $dwgOutput, '--force')) 2>&1
            $dwgExists = [IO.File]::Exists($dwgOutput)
            $dwgValid = $false
            if ($dwgExists) {
                $bytes = [IO.File]::ReadAllBytes($dwgOutput)
                $header = [Text.Encoding]::ASCII.GetString($bytes, 0, [Math]::Min(6, $bytes.Length))
                $dwgValid = $bytes.Length -gt 5000 -and $header.StartsWith('AC10')
            }
            Assert-True -Name '托盘 DWG 生成并通过校验' -Condition ($LASTEXITCODE -eq 0 -and $dwgExists -and $dwgValid) -Detail ($dwgResult -join [Environment]::NewLine)
        }
    }
}
finally {
    $root = [IO.Path]::GetFullPath($tempRoot)
    $resolved = [IO.Path]::GetFullPath($tempDirectory)
    if ($resolved.StartsWith($root, [StringComparison]::OrdinalIgnoreCase) -and (Split-Path -Leaf $resolved).StartsWith('run-')) {
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}

[PSCustomObject]@{
    Passed = $script:passed
    Failed = $script:failed
} | Format-List

if ($script:failed -gt 0) {
    exit 1
}
