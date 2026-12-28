[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ModelPath,
    [string]$CatalogPath,
    [string]$OutputPath,
    [switch]$Apply
)

$ErrorActionPreference = 'Stop'

function Get-Value {
    param([object]$Object, [string]$Name, $Default = $null)
    if ($null -eq $Object) { return $Default }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return $Default }
    return $property.Value
}

function Get-Number {
    param([object]$Object, [string]$Name, [double]$Default = 0)
    $value = Get-Value -Object $Object -Name $Name -Default $null
    $number = 0.0
    if ($null -eq $value -or -not [double]::TryParse([string]$value, [ref]$number)) {
        return $Default
    }
    return $number
}

function Convert-ToArray {
    param($Value)
    if ($null -eq $Value) { return @() }
    if ($Value -is [System.Array]) { return @($Value) }
    return @($Value)
}

function Format-Number {
    param($Value, [int]$Digits = 2)
    return ([double]$Value).ToString("F$Digits")
}

$modelFull = (Resolve-Path -LiteralPath $ModelPath).Path
$model = [IO.File]::ReadAllText($modelFull, [Text.Encoding]::UTF8) | ConvertFrom-Json

if ([string]::IsNullOrWhiteSpace($CatalogPath)) {
    $CatalogPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'assets\stacker-crane-catalog.json'
}
$catalogFull = (Resolve-Path -LiteralPath $CatalogPath).Path
$catalog = [IO.File]::ReadAllText($catalogFull, [Text.Encoding]::UTF8) | ConvertFrom-Json

$designInterface = Get-Value $model 'design_interface' (New-Object PSObject)
$stacker = Get-Value $designInterface 'stacker' (New-Object PSObject)
$throughput = Get-Value $model 'throughput' (New-Object PSObject)
$alternatives = @(Convert-ToArray (Get-Value $model 'alternatives'))
$recommendedId = [string](Get-Value $model 'recommended_alternative' '')
$recommended = $alternatives | Where-Object { [string](Get-Value $_ 'id' '') -eq $recommendedId } | Select-Object -First 1

if ($null -eq $recommended) {
    throw "找不到推荐方案 $recommendedId，无法进行堆垛机选型。"
}

$requiredLoad = Get-Number $stacker 'rated_load_kg'
$requiredLift = Get-Number $stacker 'lift_height_m'
$craneCount = Get-Number $recommended 'stacker_cranes'
$handlingEfficiency = Get-Number $recommended 'handling_efficiency' 0.85
$availability = Get-Number $throughput 'availability' (Get-Number $recommended 'availability' 0.95)
$requiredRate = [Math]::Max(
    (Get-Number $throughput 'inbound_peak_per_hour'),
    [Math]::Max(
        (Get-Number $throughput 'outbound_peak_per_hour'),
        ((Get-Number $throughput 'inbound_peak_per_hour') + (Get-Number $throughput 'outbound_peak_per_hour')) * (Get-Number $throughput 'simultaneous_factor' 0.65)
    )
) * (1 + (Get-Number $throughput 'design_margin' 0.15))

if ($requiredLoad -le 0 -or $requiredLift -le 0) {
    throw 'design_interface.stacker 的 rated_load_kg 和 lift_height_m 必须为正数。'
}
if ($craneCount -le 0) {
    throw '推荐方案的 stacker_cranes 必须为正数。'
}

$palletDesignForStroke = Get-Value $model 'pallet_design' $null
$rackDepthMm = if ($null -ne $palletDesignForStroke) { Get-Number $palletDesignForStroke 'rack_depth_mm' 0 } else { 0 }
$aisleWidthMm = Get-Number $stacker 'aisle_width_mm' 0
$carriageWidthMm = Get-Number $stacker 'carriage_width_mm' 0
$forkExtraMm = Get-Number $stacker 'fork_engagement_extra_mm' 50
$requiredForkStroke = 0.0
if ($rackDepthMm -gt 0 -and $aisleWidthMm -gt 0 -and $carriageWidthMm -gt 0 -and $aisleWidthMm -gt $carriageWidthMm) {
    $requiredForkStroke = ($aisleWidthMm - $carriageWidthMm) / 2.0 + $rackDepthMm + $forkExtraMm
}

$eligible = @()
$excluded = @()
foreach ($crane in @(Convert-ToArray (Get-Value $catalog 'models'))) {
    $id = [string](Get-Value $crane 'id' '')
    $ratedLoad = Get-Number $crane 'rated_load_kg'
    $maxLift = Get-Number $crane 'max_lift_height_m'
    $cycleTime = Get-Number $crane 'cycle_time_s'
    $cycleType = [string](Get-Value $crane 'cycle_type' 'single')
    $palletsPerCycle = Get-Number $crane 'pallets_per_cycle' 1
    $singleCapacity = if ($cycleTime -gt 0) { 3600 / $cycleTime * $palletsPerCycle * $handlingEfficiency * $availability } else { 0 }
    $totalCapacity = $singleCapacity * $craneCount
    $maxForkStroke = Get-Number $crane 'max_fork_stroke_mm' 0
    $reasons = @()
    if ($ratedLoad -lt $requiredLoad) {
        $reasons += "额定载荷 $ratedLoad kg 低于需求 $requiredLoad kg"
    }
    if ($maxLift -lt $requiredLift) {
        $reasons += "最大提升高度 $maxLift m 低于需求 $requiredLift m"
    }
    if ($requiredForkStroke -gt 0 -and $maxForkStroke -gt 0 -and $maxForkStroke + 0.5 -lt $requiredForkStroke) {
        $reasons += ("最大货叉行程 {0} mm 小于需求 {1} mm" -f (Format-Number $maxForkStroke 0), (Format-Number $requiredForkStroke 0))
    }
    if ($cycleTime -le 0) {
        $reasons += '缺少有效参考周期 cycle_time_s'
    }
    elseif ($totalCapacity + 0.0001 -lt $requiredRate) {
        $reasons += ("按 {0} 台计能力 {1} 托/小时，低于综合设计率 {2} 托/小时" -f $craneCount, (Format-Number $totalCapacity 2), (Format-Number $requiredRate 2))
    }

    $result = [PSCustomObject]@{
        id = $id
        model = [string](Get-Value $crane 'model' '')
        configuration = [string](Get-Value $crane 'configuration' '')
        rated_load_kg = $ratedLoad
        max_lift_height_m = $maxLift
        travel_speed_m_per_min = Get-Number $crane 'travel_speed_m_per_min'
        lift_speed_m_per_min = Get-Number $crane 'lift_speed_m_per_min'
        fork_speed_m_per_min = Get-Number $crane 'fork_speed_m_per_min'
        cycle_time_s = $cycleTime
        cycle_type = $cycleType
        pallets_per_cycle = $palletsPerCycle
        max_fork_stroke_mm = $maxForkStroke
        aisle_width_mm = Get-Number $crane 'aisle_width_mm'
        single_capacity_per_hour = [Math]::Round($singleCapacity, 2)
        total_capacity_per_hour = [Math]::Round($totalCapacity, 2)
        surplus_per_hour = [Math]::Round($totalCapacity - $requiredRate, 2)
        surplus_ratio = if ($requiredRate -gt 0) { [Math]::Round(($totalCapacity - $requiredRate) / $requiredRate, 3) } else { 0 }
        pros = @(Convert-ToArray (Get-Value $crane 'pros'))
        cons = @(Convert-ToArray (Get-Value $crane 'cons'))
        source = [string](Get-Value $crane 'source' '')
    }
    if ($reasons.Count -eq 0) {
        $result | Add-Member -NotePropertyName status -NotePropertyValue '可选' -Force
        $eligible += $result
    }
    else {
        $result | Add-Member -NotePropertyName status -NotePropertyValue '不满足' -Force
        $result | Add-Member -NotePropertyName reasons -NotePropertyValue $reasons -Force
        $excluded += $result
    }
}

Write-Host '堆垛机选型条件：'
Write-Host ("  额定载荷 ≥ {0} kg；提升高度 ≥ {1} m；需满足 {2} 台合计 ≥ {3} 托/小时（效率 {4}，可用性 {5}）" -f $requiredLoad, $requiredLift, $craneCount, (Format-Number $requiredRate 2), (Format-Number $handlingEfficiency 2), (Format-Number $availability 2))
Write-Host ''

if ($eligible.Count -eq 0) {
    Write-Host '没有满足全部条件的候选配置。请复核载荷/提升高度/吞吐，或调整台数、载货台或供方样本。'
}
else {
    Write-Host ("可选候选配置（{0} 项）：" -f $eligible.Count)
    $eligible |
        Select-Object id, model, rated_load_kg, max_lift_height_m, cycle_time_s, single_capacity_per_hour, total_capacity_per_hour, surplus_ratio |
        Format-Table -AutoSize | Out-String -Width 240 | Write-Host
    foreach ($item in $eligible) {
        Write-Host ("[{0}] {1}" -f $item.id, $item.model)
        Write-Host ("  优点：" + ($item.pros -join '；'))
        Write-Host ("  缺点：" + ($item.cons -join '；'))
        Write-Host ("  数据来源：" + $item.source)
    }
}

if ($excluded.Count -gt 0) {
    Write-Host ''
    Write-Host ("不满足当前条件的配置（{0} 项）：" -f $excluded.Count)
    foreach ($item in $excluded) {
        Write-Host ("  - {0} {1}：{2}" -f $item.id, $item.model, ($item.reasons -join '；'))
    }
}

$report = [PSCustomObject]@{
    requirements = [PSCustomObject]@{
        rated_load_kg = $requiredLoad
        lift_height_m = $requiredLift
        stacker_cranes = $craneCount
        required_rate_per_hour = [Math]::Round($requiredRate, 2)
        handling_efficiency = $handlingEfficiency
        availability = $availability
        required_fork_stroke_mm = [Math]::Round($requiredForkStroke, 1)
        catalog = $catalogFull
        note = [string](Get-Value $catalog 'catalog_note' '')
    }
    eligible = $eligible
    excluded = $excluded
}

if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
    $fullOutput = [IO.Path]::GetFullPath($OutputPath)
    [IO.File]::WriteAllText($fullOutput, ($report | ConvertTo-Json -Depth 20), (New-Object Text.UTF8Encoding($false)))
    Write-Host ''
    Write-Host "选型报告已写入：$fullOutput"
}

if ($Apply) {
    $selection = Get-Value $model 'stacker_crane_selection' $null
    if ($null -eq $selection) {
        $selection = [PSCustomObject]@{}
        $model | Add-Member -NotePropertyName 'stacker_crane_selection' -NotePropertyValue $selection -Force
    }
    $skillRoot = Split-Path -Parent $PSScriptRoot
    $catalogRef = $CatalogPath
    if ($catalogFull.StartsWith($skillRoot, [StringComparison]::OrdinalIgnoreCase)) {
        $catalogRef = $catalogFull.Substring($skillRoot.Length).TrimStart('\', '/').Replace('\', '/')
    }
    $selection | Add-Member -NotePropertyName 'catalog_path' -NotePropertyValue $catalogRef -Force
    $selection | Add-Member -NotePropertyName 'catalog_note' -NotePropertyValue ([string](Get-Value $catalog 'catalog_note' '')) -Force
    $selection | Add-Member -NotePropertyName 'candidates' -NotePropertyValue $eligible -Force
    $selectedId = [string](Get-Value $selection 'selected_id' '')
    if ([string]::IsNullOrWhiteSpace($selectedId)) {
        $selection | Add-Member -NotePropertyName 'selection_status' -NotePropertyValue '待用户选择' -Force
    }
    else {
        $chosen = $eligible | Where-Object { $_.id -eq $selectedId } | Select-Object -First 1
        if ($null -eq $chosen) {
            throw "已选堆垛机 $selectedId 不在当前可选候选中，请重新确认。"
        }
        $selection | Add-Member -NotePropertyName 'selection_status' -NotePropertyValue '已选择' -Force
        $selection | Add-Member -NotePropertyName 'selected_model' -NotePropertyValue $chosen.model -Force
        $selection | Add-Member -NotePropertyName 'selected_cycle_time_s' -NotePropertyValue $chosen.cycle_time_s -Force
    }
    [IO.File]::WriteAllText($modelFull, ($model | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    Write-Host "候选配置已写回模型：$modelFull"
}

if ($eligible.Count -eq 0) {
    exit 2
}
