[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ModelPath
)

$ErrorActionPreference = 'Stop'
$errors = New-Object System.Collections.Generic.List[string]
$warnings = New-Object System.Collections.Generic.List[string]

function Add-Error {
    param([string]$Message)
    $errors.Add($Message)
}

function Add-Warning {
    param([string]$Message)
    $warnings.Add($Message)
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
    if ($Value -is [System.Array]) {
        return @($Value)
    }
    return @($Value)
}

function Format-Number {
    param($Value, [int]$Digits = 2)
    return ([double]$Value).ToString("F$Digits")
}

function Test-Overlap {
    param(
        [object]$A,
        [object]$B
    )
    $ax1 = Get-Number $A 'x_m'
    $ay1 = Get-Number $A 'y_m'
    $ax2 = $ax1 + (Get-Number $A 'width_m')
    $ay2 = $ay1 + (Get-Number $A 'depth_m')
    $bx1 = Get-Number $B 'x_m'
    $by1 = Get-Number $B 'y_m'
    $bx2 = $bx1 + (Get-Number $B 'width_m')
    $by2 = $by1 + (Get-Number $B 'depth_m')
    return ($ax1 -lt $bx2 -and $ax2 -gt $bx1 -and $ay1 -lt $by2 -and $ay2 -gt $by1)
}

$path = (Resolve-Path -LiteralPath $ModelPath).Path
$raw = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8)
try {
    $model = $raw | ConvertFrom-Json
}
catch {
    throw "design-model.json 不是有效 JSON：$($_.Exception.Message)"
}

$requiredTopLevel = @(
    'document', 'project', 'basis', 'requirements', 'goods', 'inventory',
    'throughput', 'site', 'alternatives', 'recommended_alternative',
    'design_interface', 'layout', 'equipment', 'software', 'operations',
    'safety', 'investment', 'schedule', 'risks', 'assumptions', 'open_issues',
    'narrative'
)

foreach ($name in $requiredTopLevel) {
    if ($null -eq $model.PSObject.Properties[$name]) {
        Add-Error "缺少顶层字段：$name"
    }
}

$document = Get-Value $model 'document' (New-Object PSObject)
if ([string]::IsNullOrWhiteSpace([string](Get-Value $document 'project_name' ''))) {
    Add-Error 'document.project_name 不能为空。'
}
if ([string]::IsNullOrWhiteSpace([string](Get-Value $document 'customer' ''))) {
    Add-Error 'document.customer 不能为空。'
}
if ([string]::IsNullOrWhiteSpace([string](Get-Value $document 'contractor' ''))) {
    Add-Error 'document.contractor 不能为空。'
}

$requirements = @(Convert-ToArray (Get-Value $model 'requirements'))
if ($requirements.Count -eq 0) {
    Add-Error 'requirements 至少需要一项可追溯需求。'
}
$requirementIds = @{}
foreach ($requirement in $requirements) {
    $id = [string](Get-Value $requirement 'id' '')
    if ([string]::IsNullOrWhiteSpace($id)) {
        Add-Error '每条 requirements 记录都必须有 id。'
    }
    elseif ($requirementIds.ContainsKey($id)) {
        Add-Error "需求编号重复：$id"
    }
    else {
        $requirementIds[$id] = $true
    }
    foreach ($field in @('requirement', 'design_response', 'acceptance')) {
        if ([string]::IsNullOrWhiteSpace([string](Get-Value $requirement $field ''))) {
            Add-Error "需求 $id 缺少 $field。"
        }
    }
}

$goods = Get-Value $model 'goods' (New-Object PSObject)
$pallet = Get-Value $goods 'pallet' (New-Object PSObject)
foreach ($field in @('length_mm', 'width_mm', 'height_mm', 'load_kg')) {
    if ((Get-Number $pallet $field) -le 0) {
        Add-Error "goods.pallet.$field 必须为正数。"
    }
}

$inventory = Get-Value $model 'inventory' (New-Object PSObject)
$peakPallets = Get-Number $inventory 'peak_pallets'
$growthRate = Get-Number $inventory 'growth_rate'
$occupancy = Get-Number $inventory 'occupancy_target'
$calculatedPositions = Get-Number $inventory 'calculated_positions'
if ($peakPallets -le 0) {
    Add-Error 'inventory.peak_pallets 必须为正数。'
}
if ($occupancy -le 0 -or $occupancy -gt 1) {
    Add-Error 'inventory.occupancy_target 必须位于 0 到 1 之间。'
}
if ($growthRate -lt 0) {
    Add-Error 'inventory.growth_rate 不能为负数。'
}
if ($peakPallets -gt 0 -and $occupancy -gt 0) {
    $minimumPositions = [Math]::Ceiling(($peakPallets * (1 + $growthRate)) / $occupancy)
    if ($calculatedPositions -lt $minimumPositions) {
        Add-Error "库存计算不闭合：calculated_positions=$calculatedPositions，至少需要 $minimumPositions。"
    }
}
else {
    $minimumPositions = 0
}

$alternatives = @(Convert-ToArray (Get-Value $model 'alternatives'))
if ($alternatives.Count -lt 2) {
    Add-Error '至少需要两个候选方案。'
}

$recommendedId = [string](Get-Value $model 'recommended_alternative' '')
$recommended = $alternatives | Where-Object { [string](Get-Value $_ 'id' '') -eq $recommendedId } | Select-Object -First 1
if ([string]::IsNullOrWhiteSpace($recommendedId)) {
    Add-Error 'recommended_alternative 不能为空。'
}
elseif ($null -eq $recommended) {
    Add-Error "推荐方案 $recommendedId 不在 alternatives 中。"
}

foreach ($alternative in $alternatives) {
    $id = [string](Get-Value $alternative 'id' '')
    $positions = Get-Number $alternative 'positions'
    if ($positions -lt $minimumPositions) {
        Add-Error "候选方案 $id 的货位不足：$positions，至少需要 $minimumPositions。"
    }
    foreach ($field in @('rack_rows', 'levels', 'bays_per_row', 'stacker_cranes')) {
        if ((Get-Number $alternative $field) -le 0) {
            Add-Error "候选方案 $id 的 $field 必须为正数。"
        }
    }
    $rackRows = Get-Number $alternative 'rack_rows'
    $levels = Get-Number $alternative 'levels'
    $baysPerRow = Get-Number $alternative 'bays_per_row'
    $stackerCranes = Get-Number $alternative 'stacker_cranes'
    $palletsPerBay = Get-Number $alternative 'pallets_per_bay' 1
    if ($palletsPerBay -le 0) {
        Add-Error "候选方案 $id 的 pallets_per_bay 必须为正数。"
    }
    else {
        $expectedPositions = $rackRows * $levels * $baysPerRow * $palletsPerBay
        if ([Math]::Abs($positions - $expectedPositions) -gt 0.5) {
            Add-Error "候选方案 $id 的 positions=$positions 与 rack_rows×levels×bays_per_row×pallets_per_bay=$expectedPositions 不一致。"
        }
    }
    if ($rackRows -gt 0) {
        if (($rackRows % 2) -ne 0) {
            Add-Error "候选方案 $id 的 rack_rows=$rackRows 必须为偶数，才能按每巷道两侧各一排货架布置。"
        }
        else {
            $aisleCount = [int]($rackRows / 2)
            if ($stackerCranes -ne $aisleCount) {
                Add-Error "候选方案 $id 每条巷道需一台堆垛机：rack_rows=$rackRows 对应 $aisleCount 条巷道，但 stacker_cranes=$stackerCranes。如有转轨等特殊布置，请在模型说明并人工复核。"
            }
        }
    }
    $cycleType = [string](Get-Value $alternative 'cycle_type' 'single')
    $palletsPerCycle = Get-Number $alternative 'pallets_per_cycle' 1
    if (@('single', 'dual') -notcontains $cycleType) {
        Add-Error "候选方案 $id 的 cycle_type 必须为 single（单循环）或 dual（复合循环）。"
    }
    elseif ($cycleType -eq 'single' -and [Math]::Abs($palletsPerCycle - 1) -gt 0.001) {
        Add-Error "候选方案 $id 为单循环，pallets_per_cycle 应为 1。"
    }
    elseif ($cycleType -eq 'dual' -and $palletsPerCycle -lt 2) {
        Add-Error "候选方案 $id 为复合循环（dual），pallets_per_cycle 应不少于 2。"
    }
}

$site = Get-Value $model 'site' (New-Object PSObject)
$siteLength = Get-Number $site 'clear_length_m'
$siteWidth = Get-Number $site 'clear_width_m'
$siteHeight = Get-Number $site 'clear_height_m'
if ($siteLength -le 0 -or $siteWidth -le 0 -or $siteHeight -le 0) {
    Add-Error 'site 的净长、净宽和净高必须为正数。'
}
foreach ($sideField in @('inbound_side', 'outbound_side')) {
    if ([string]::IsNullOrWhiteSpace([string](Get-Value $site $sideField ''))) {
        $sideLabel = if ($sideField -eq 'inbound_side') { '入库侧' } else { '出库侧' }
        Add-Error "site.$sideField 未填写：需求书未说明$sideLabel时必须先向甲方追问，不得默认。"
    }
}
$accessConstraints = @(Convert-ToArray (Get-Value $site 'access_constraints'))
if ($accessConstraints.Count -eq 0) {
    Add-Error 'site.access_constraints 至少需要一条场地出入口、道路或消防车道限制；需求书未说明时须先追问。'
}

$designInterface = Get-Value $model 'design_interface' $null
if ($null -eq $designInterface) {
    Add-Error 'design_interface 不能为空。必须记录托盘、货架、堆垛机、输送和土建交接参数。'
}
else {
    $palletInterface = Get-Value $designInterface 'pallet_interface' (New-Object PSObject)
    $rackModule = Get-Value $designInterface 'rack_module' (New-Object PSObject)
    $stackerInterface = Get-Value $designInterface 'stacker' (New-Object PSObject)
    $conveyorInterface = Get-Value $designInterface 'conveyor' (New-Object PSObject)
    $civilInterface = Get-Value $designInterface 'civil' (New-Object PSObject)
    $drawingNotes = @(Convert-ToArray (Get-Value $designInterface 'drawing_notes'))

    $palletLoad = Get-Number $pallet 'load_kg'
    if ((Get-Number $palletInterface 'rated_load_kg') -lt $palletLoad) {
        Add-Error '托盘接口额定载荷低于货物单元重量。'
    }
    foreach ($field in @('bay_pitch_mm', 'level_pitch_mm', 'horizontal_clearance_mm', 'side_clearance_mm', 'top_clearance_mm', 'sprinkler_clearance_mm', 'rack_height_m', 'roof_clearance_m')) {
        if ((Get-Number $rackModule $field) -le 0) {
            Add-Error "design_interface.rack_module.$field 必须为正数。"
        }
    }
    $rackEnvelope = (Get-Number $rackModule 'rack_height_m') + (Get-Number $rackModule 'roof_clearance_m')
    if ($siteHeight -gt 0 -and $rackEnvelope -gt ($siteHeight + 0.0001)) {
        Add-Error "货架顶部包络 $rackEnvelope m 加屋面/检修净空后超过场地净高 $siteHeight m。"
    }
    if ((Get-Number $stackerInterface 'rated_load_kg') -lt $palletLoad) {
        Add-Error '堆垛机额定载荷低于货物单元重量。'
    }
    if ((Get-Number $stackerInterface 'lift_height_m') -gt (Get-Number $rackModule 'rack_height_m')) {
        Add-Error '堆垛机提升高度超过货架顶部包络。'
    }
    foreach ($field in @('travel_speed_m_per_min', 'lift_speed_m_per_min', 'fork_speed_m_per_min', 'aisle_safety_clearance_mm', 'end_stop_clearance_mm')) {
        if ((Get-Number $stackerInterface $field) -le 0) {
            Add-Error "design_interface.stacker.$field 必须为正数。"
        }
    }
    if ((Get-Number $conveyorInterface 'rated_load_kg') -lt $palletLoad) {
        Add-Error '输送机接口额定载荷低于货物单元重量。'
    }
    foreach ($field in @('surface_height_mm', 'speed_m_per_min', 'capacity_per_hour', 'chain_count')) {
        if ((Get-Number $conveyorInterface $field) -le 0) {
            Add-Error "design_interface.conveyor.$field 必须为正数。"
        }
    }
    if ([string]::IsNullOrWhiteSpace([string](Get-Value $civilInterface 'floor_flatness' '')) -or
        [string]::IsNullOrWhiteSpace([string](Get-Value $civilInterface 'settlement_limit' '')) -or
        [string]::IsNullOrWhiteSpace([string](Get-Value $civilInterface 'foundation_interface' ''))) {
        Add-Error '土建接口必须说明平整度、沉降限制和基础移交条件。'
    }
    if ($drawingNotes.Count -eq 0) {
        Add-Error 'design_interface.drawing_notes 至少需要一项图纸发布控制要求。'
    }
}

$layout = Get-Value $model 'layout' (New-Object PSObject)
$areas = @(Convert-ToArray (Get-Value $layout 'areas'))
if ($areas.Count -eq 0) {
    Add-Error 'layout.areas 至少需要一个区域。'
}
for ($index = 0; $index -lt $areas.Count; $index++) {
    $area = $areas[$index]
    $name = [string](Get-Value $area 'name' "区域$index")
    $x = Get-Number $area 'x_m'
    $y = Get-Number $area 'y_m'
    $width = Get-Number $area 'width_m'
    $depth = Get-Number $area 'depth_m'
    if ($x -lt 0 -or $y -lt 0 -or $width -le 0 -or $depth -le 0) {
        Add-Error "布局区域 $name 的坐标或尺寸无效。"
        continue
    }
    if (($x + $width) -gt ($siteLength + 0.0001) -or ($y + $depth) -gt ($siteWidth + 0.0001)) {
        Add-Error "布局区域 $name 超出场地边界。"
    }
}
for ($first = 0; $first -lt $areas.Count; $first++) {
    for ($second = $first + 1; $second -lt $areas.Count; $second++) {
        if (Test-Overlap $areas[$first] $areas[$second]) {
            Add-Error "布局区域重叠：$([string](Get-Value $areas[$first] 'name')) 与 $([string](Get-Value $areas[$second] 'name'))。"
        }
    }
}

$areaNames = @{}
foreach ($area in $areas) {
    $areaName = [string](Get-Value $area 'name' '')
    if (-not [string]::IsNullOrWhiteSpace($areaName)) {
        $areaNames[$areaName] = $true
    }
}
$layoutFlows = @(Convert-ToArray (Get-Value $layout 'flows'))
if ($layoutFlows.Count -eq 0) {
    Add-Error 'layout.flows 至少需要一条流程，用于确认物流流向；流向未明确时须先向甲方追问。'
}
foreach ($flow in $layoutFlows) {
    $flowName = [string](Get-Value $flow 'name' '')
    foreach ($endpoint in @('from', 'to')) {
        $endpointName = [string](Get-Value $flow $endpoint '')
        if ([string]::IsNullOrWhiteSpace($endpointName) -or -not $areaNames.ContainsKey($endpointName)) {
            Add-Error "layout.flows 中流程「$flowName」的 $endpoint 必须等于 layout.areas 中的区域名称：$endpointName"
        }
    }
}

# 货架几何与场地/货位数的闭合校核
$rackGeom = Get-Value $designInterface 'rack_module' (New-Object PSObject)
$stackerGeom = Get-Value $designInterface 'stacker' (New-Object PSObject)
$palletDesignGeom = Get-Value $model 'pallet_design' $null
$bayPitch = Get-Number $rackGeom 'bay_pitch_mm'
$levelPitch = Get-Number $rackGeom 'level_pitch_mm'
$bayDepth = Get-Number $rackGeom 'bay_depth_mm'
$uprightWidth = Get-Number $rackGeom 'upright_width_mm' 0
$rackHeight = Get-Number $rackGeom 'rack_height_m'
$topClearance = Get-Number $rackGeom 'top_clearance_mm' 0
$endStopClearance = Get-Number $stackerGeom 'end_stop_clearance_mm' 0
$aisleWidth = Get-Number $stackerGeom 'aisle_width_mm' 0
if ($palletDesignGeom -and $bayPitch -gt 0) {
    $maxPalletsPerBay = 1.0
    foreach ($alternative in $alternatives) {
        $ppb = Get-Number $alternative 'pallets_per_bay' 1
        if ($ppb -gt $maxPalletsPerBay) { $maxPalletsPerBay = $ppb }
    }
    $alongBeam = Get-Number $palletDesignGeom 'along_beam_mm' 0
    $sideClearance = Get-Number $rackGeom 'side_clearance_mm' 0
    if ($alongBeam -gt 0) {
        $requiredBayPitch = $maxPalletsPerBay * $alongBeam + 2 * $sideClearance + $uprightWidth
        if ($bayPitch + 0.5 -lt $requiredBayPitch) {
            Add-Error ("货位节距不足：bay_pitch_mm={0} mm，小于 每单元托盘数×沿梁尺寸 + 两侧间隙 + 立柱宽 = {1} mm。" -f (Format-Number $bayPitch 0), (Format-Number $requiredBayPitch 0))
        }
    }
}
$palletHeightMax = Get-Number $pallet 'height_mm' 0
if ($levelPitch -gt 0 -and $palletHeightMax -gt 0 -and $topClearance -ge 0) {
    $requiredLevelPitch = $palletHeightMax + $topClearance
    if ($levelPitch + 0.5 -lt $requiredLevelPitch) {
        Add-Error ("层高不足：level_pitch_mm={0} mm，小于 含货最大高度 {1} mm + 顶部净空 {2} mm = {3} mm。" -f (Format-Number $levelPitch 0), (Format-Number $palletHeightMax 0), (Format-Number $topClearance 0), (Format-Number $requiredLevelPitch 0))
    }
}
$maxLevels = 0.0
foreach ($alternative in $alternatives) {
    $lv = Get-Number $alternative 'levels' 0
    if ($lv -gt $maxLevels) { $maxLevels = $lv }
}
if ($levelPitch -gt 0 -and $maxLevels -gt 0 -and $rackHeight -gt 0) {
    $minRackHeight = $maxLevels * $levelPitch / 1000.0
    if ($rackHeight + 0.001 -lt $minRackHeight) {
        Add-Error ("货架高度不足：rack_height_m={0} m，小于 最大层数 {1} × 层高 {2} m = {3} m。" -f (Format-Number $rackHeight 2), (Format-Number $maxLevels 0), (Format-Number ($levelPitch / 1000.0) 2), (Format-Number $minRackHeight 2))
    }
}
$storageArea = @($areas | Where-Object { [string](Get-Value $_ 'name' '') -match '存储' }) | Select-Object -First 1
if ($null -eq $storageArea) {
    Add-Warning '未找到名称含“存储”的布局区域，未校核货架长度与排布深度是否落在存储区内。'
}
elseif ($bayPitch -gt 0) {
    $storageLengthM = Get-Number $storageArea 'width_m'
    $storageDepthM = Get-Number $storageArea 'depth_m'
    foreach ($alternative in $alternatives) {
        $altId = [string](Get-Value $alternative 'id' '')
        $bays = Get-Number $alternative 'bays_per_row'
        $rows = Get-Number $alternative 'rack_rows'
        $rackLengthM = $bays * $bayPitch / 1000.0 + 2 * $endStopClearance / 1000.0
        if ($rackLengthM -gt $storageLengthM + 0.001) {
            Add-Error ("候选方案 $altId 货架排不下：{0} 个货位单元 × {1} mm 节距 + 两端缓冲 {2} m = {3} m，超过存储区长度 {4} m（可放约 {5} 个单元）。" -f (Format-Number $bays 0), (Format-Number $bayPitch 0), (Format-Number (2 * $endStopClearance / 1000.0) 2), (Format-Number $rackLengthM 2), (Format-Number $storageLengthM 2), [Math]::Floor(($storageLengthM - 2 * $endStopClearance / 1000.0) * 1000.0 / $bayPitch))
        }
        if ($bayDepth -gt 0 -and $aisleWidth -gt 0 -and $storageDepthM -gt 0) {
            $aisles = [Math]::Ceiling($rows / 2.0)
            $requiredDepthM = $rows * $bayDepth / 1000.0 + $aisles * $aisleWidth / 1000.0
            if ($requiredDepthM -gt $storageDepthM + 0.001) {
                Add-Error ("候选方案 $altId 货架深度排不下：{0} 排 × {1} m + {2} 条巷道 × {3} m = {4} m，超过存储区深度 {5} m。" -f (Format-Number $rows 0), (Format-Number ($bayDepth / 1000.0) 2), (Format-Number $aisles 0), (Format-Number ($aisleWidth / 1000.0) 2), (Format-Number $requiredDepthM 2), (Format-Number $storageDepthM 2))
            }
        }
    }
}

$throughput = Get-Value $model 'throughput' (New-Object PSObject)
$inbound = Get-Number $throughput 'inbound_peak_per_hour'
$outbound = Get-Number $throughput 'outbound_peak_per_hour'
$simultaneous = Get-Number $throughput 'simultaneous_factor' 0.65
$margin = Get-Number $throughput 'design_margin' 0.15
if ($inbound -le 0 -or $outbound -le 0) {
    Add-Error '峰值入库和出库吞吐必须为正数。'
}
if ($simultaneous -le 0 -or $simultaneous -gt 1) {
    Add-Error 'throughput.simultaneous_factor 必须位于 0 到 1 之间。'
}
if ($margin -lt 0 -or $margin -gt 1) {
    Add-Error 'throughput.design_margin 必须位于 0 到 1 之间。'
}

$requiredRate = [Math]::Max($inbound, [Math]::Max($outbound, ($inbound + $outbound) * $simultaneous)) * (1 + $margin)
$pickingLines = Get-Number $throughput 'picking_lines_peak_per_hour'
$lineSeconds = Get-Number $throughput 'line_processing_seconds'
$stationUtilization = Get-Number $throughput 'station_utilization' 0.85
$minimumPickingStations = 0
if ($pickingLines -gt 0 -and $lineSeconds -gt 0) {
    if ($stationUtilization -le 0 -or $stationUtilization -gt 1) {
        Add-Error 'throughput.station_utilization 必须位于 0 到 1 之间。'
    }
    else {
        $minimumPickingStations = [Math]::Ceiling($pickingLines * $lineSeconds / 3600 / $stationUtilization)
    }
}
elseif ($pickingLines -gt 0 -or $lineSeconds -gt 0) {
    Add-Error 'throughput 的拣选需求不完整：picking_lines_peak_per_hour 与 line_processing_seconds 必须同时提供正数，或同时省略（整托出入库项目）。'
}
$recommendedCapacity = 0
$nMinus1Capacity = 0
if ($null -ne $recommended) {
    $cycleTime = Get-Number $recommended 'cycle_time_s'
    $handlingEfficiency = Get-Number $recommended 'handling_efficiency' 0.85
    $availability = Get-Number $throughput 'availability' (Get-Number $recommended 'availability' 0.95)
    $craneCount = Get-Number $recommended 'stacker_cranes'
    $cycleType = [string](Get-Value $recommended 'cycle_type' 'single')
    $palletsPerCycle = if ($cycleType -eq 'dual') { Get-Number $recommended 'pallets_per_cycle' 2 } else { Get-Number $recommended 'pallets_per_cycle' 1 }
    if ($cycleTime -le 0) {
        Add-Error '推荐方案缺少有效的 cycle_time_s。'
    }
    if ($handlingEfficiency -le 0 -or $handlingEfficiency -gt 1 -or $availability -le 0 -or $availability -gt 1) {
        Add-Error '设备效率或可用性必须位于 0 到 1 之间。'
    }
    if ($palletsPerCycle -le 0) {
        Add-Error '推荐方案的 pallets_per_cycle 必须为正数。'
    }
    $craneCapacity = if ($cycleTime -gt 0) { 3600 / $cycleTime * $palletsPerCycle * $handlingEfficiency * $availability } else { 0 }
    $recommendedCapacity = $craneCapacity * $craneCount
    $nMinus1Capacity = $craneCapacity * [Math]::Max(0, ($craneCount - 1))
    if ($recommendedCapacity + 0.0001 -lt $requiredRate) {
        Add-Error ("推荐方案吞吐不足：设计需求 {0:N2} 托/小时，设备能力 {1:N2} 托/小时。" -f $requiredRate, $recommendedCapacity)
    }
    $nMinus1Policy = [string](Get-Value $throughput 'n_minus_1_policy' 'full')
    $nMinus1Target = Get-Number $throughput 'n_minus_1_required_per_hour' $requiredRate
    if ($nMinus1Capacity + 0.0001 -lt $nMinus1Target) {
        if ($nMinus1Policy -eq 'acknowledged') {
            Add-Warning ("N-1 降级能力 {0:N2} 托/小时低于目标 {1:N2} 托/小时，已按 acknowledged 记录，须在交付书写明降级运行方案。" -f $nMinus1Capacity, $nMinus1Target)
        }
        else {
            Add-Error ("N-1 能力不足：任一单机停机后剩 {0:N2} 托/小时，低于 N-1 目标 {1:N2} 托/小时（n_minus_1_policy=full；如甲方接受降级运行，可设 n_minus_1_policy=acknowledged 并写明降级方案）。" -f $nMinus1Capacity, $nMinus1Target)
        }
    }
    if ($minimumPickingStations -gt 0 -and (Get-Number $recommended 'picking_stations') -lt $minimumPickingStations) {
        Add-Error "推荐方案拣选站不足：至少需要 $minimumPickingStations 个，当前为 $(Get-Number $recommended 'picking_stations') 个。"
    }
}

# 输送机能力校核：不能仅检查大于 0，必须不低于综合设计率
$conveyorInterfaceCheck = Get-Value $designInterface 'conveyor' (New-Object PSObject)
$conveyorCapacity = Get-Number $conveyorInterfaceCheck 'capacity_per_hour'
if ($conveyorCapacity -gt 0 -and $conveyorCapacity + 0.0001 -lt $requiredRate) {
    Add-Error ("输送系统能力不足：capacity_per_hour={0:N2} 托/小时，低于综合设计率 {1:N2} 托/小时。" -f $conveyorCapacity, $requiredRate)
}
foreach ($alternative in $alternatives) {
    $altConveyor = Get-Number $alternative 'conveyor_capacity_per_hour' 0
    if ($altConveyor -gt 0 -and $altConveyor + 0.0001 -lt $requiredRate) {
        Add-Error ("候选方案 $([string](Get-Value $alternative 'id' '')) 的 conveyor_capacity_per_hour={0} 低于综合设计率 {1:N2} 托/小时。" -f $altConveyor, $requiredRate)
    }
}

foreach ($name in @('software', 'operations', 'safety', 'investment')) {
    if ($null -eq (Get-Value $model $name)) {
        Add-Error "$name 不能为空。"
    }
}

$equipment = @(Convert-ToArray (Get-Value $model 'equipment'))
if ($equipment.Count -eq 0) {
    Add-Error 'equipment 至少需要一项设备。'
}
foreach ($item in $equipment) {
    if ((Get-Number $item 'quantity') -le 0) {
        Add-Error "设备 $([string](Get-Value $item 'name' '')) 的 quantity 必须为正数。"
    }
}

$assumptions = @(Convert-ToArray (Get-Value $model 'assumptions'))
if ($assumptions.Count -eq 0) {
    Add-Warning '模型没有显式假设。请确认所有设计输入均直接来自甲方需求。'
}
if ($requirements.Count -gt 0) {
    foreach ($requirement in $requirements) {
        $status = [string](Get-Value $requirement 'status' '')
        if ($status -eq '偏差') {
            Add-Warning "需求 $([string](Get-Value $requirement 'id')) 存在设计偏差，必须在交付书中明确说明。"
        }
    }
}

$narrativeKeys = @(
    'executive_summary', 'project_overview', 'design_basis', 'requirement_analysis',
    'data_analysis', 'capacity_design', 'throughput_design', 'solution_selection',
    'equipment_design', 'layout_design', 'process_design', 'software_design',
    'safety_design', 'implementation', 'investment', 'acceptance', 'risk_management'
)
$narrative = Get-Value $model 'narrative' (New-Object PSObject)
foreach ($key in $narrativeKeys) {
    $paragraphs = @(Convert-ToArray (Get-Value $narrative $key))
    if ($paragraphs.Count -eq 0 -or [string]::IsNullOrWhiteSpace([string]$paragraphs[0])) {
        Add-Error "narrative.$key 至少需要一个非空段落。"
    }
}

$palletDesign = Get-Value $model 'pallet_design' $null
if ($null -ne $palletDesign) {
    foreach ($field in @('length_mm', 'width_mm', 'height_mm', 'entry_height_mm', 'fork_opening_width_mm', 'dynamic_load_kg', 'static_load_kg', 'rack_load_kg', 'rack_depth_mm', 'along_beam_mm')) {
        if ((Get-Number $palletDesign $field) -le 0) {
            Add-Error "pallet_design.$field 必须为正数。"
        }
    }
    $rackModuleForPallet = Get-Value $designInterface 'rack_module' (New-Object PSObject)
    if ((Get-Number $rackModuleForPallet 'bay_depth_mm') -le 0) {
        Add-Error '存在 pallet_design 时，design_interface.rack_module.bay_depth_mm 必须填写（货物进深计算结果）。'
    }
    $stackerForPallet = Get-Value $designInterface 'stacker' (New-Object PSObject)
    if ((Get-Number $stackerForPallet 'fork_length_mm') -le 0) {
        Add-Error '存在 pallet_design 时，design_interface.stacker.fork_length_mm 必须填写（货叉长度校核）。'
    }
    if ((Get-Number $stackerForPallet 'fork_stroke_mm') -le 0) {
        Add-Error '存在 pallet_design 时，design_interface.stacker.fork_stroke_mm 必须填写（货叉最大行程校核）。'
    }
    $palletOwnWeight = Get-Number $palletDesign 'weight_kg'
    if ($palletOwnWeight -le 0) {
        Add-Error 'pallet_design.weight_kg 必须为正数（用于额定载荷和力学计算，不能漏计托盘自重）。'
    }
    else {
        $unitGrossWeight = (Get-Number $pallet 'load_kg') + $palletOwnWeight
        $stackerRated = Get-Number $stackerForPallet 'rated_load_kg'
        if ($stackerRated -lt $unitGrossWeight) {
            Add-Error ("堆垛机额定载荷 {0} kg 小于单托毛重 {1} kg（货物 {2} + 托盘自重 {3}）。" -f $stackerRated, $unitGrossWeight, (Get-Number $pallet 'load_kg'), $palletOwnWeight)
        }
        $palletInterfaceForLoad = Get-Value $designInterface 'pallet_interface' (New-Object PSObject)
        if ((Get-Number $palletInterfaceForLoad 'rated_load_kg') -lt $unitGrossWeight) {
            Add-Error ("托盘接口额定载荷 {0} kg 小于单托毛重 {1} kg。" -f (Get-Number $palletInterfaceForLoad 'rated_load_kg'), $unitGrossWeight)
        }
        $conveyorForLoad = Get-Value $designInterface 'conveyor' (New-Object PSObject)
        if ((Get-Number $conveyorForLoad 'rated_load_kg') -lt $unitGrossWeight) {
            Add-Error ("输送机接口额定载荷 {0} kg 小于单托毛重 {1} kg。" -f (Get-Number $conveyorForLoad 'rated_load_kg'), $unitGrossWeight)
        }
    }
}

$stackerCraneSelection = Get-Value $model 'stacker_crane_selection' $null
if ($null -ne $stackerCraneSelection) {
    $selectedCraneId = [string](Get-Value $stackerCraneSelection 'selected_id' '')
    if ([string]::IsNullOrWhiteSpace($selectedCraneId)) {
        Add-Error 'stacker_crane_selection.selected_id 未填写：堆垛机型号须由用户在候选中选择后再生成交付书。'
    }
    $craneCandidates = @(Convert-ToArray (Get-Value $stackerCraneSelection 'candidates'))
    if ($craneCandidates.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($selectedCraneId)) {
        $matchedCrane = $craneCandidates | Where-Object { [string](Get-Value $_ 'id' '') -eq $selectedCraneId } | Select-Object -First 1
        if ($null -eq $matchedCrane) {
            Add-Error "stacker_crane_selection.selected_id=$selectedCraneId 不在 candidates 中。"
        }
    }
    $motorSupply = [string](Get-Value $stackerCraneSelection 'motor_supply' '')
    if (@('含电机', '不含电机') -notcontains $motorSupply) {
        Add-Warning 'stacker_crane_selection.motor_supply 未明确：按成套堆垛机默认含电机处理；只有改造/自建/分包采购时才需按不含电机补选。'
    }
}

$engineeringChecks = Get-Value $model 'engineering_checks' $null
if ($null -ne $engineeringChecks) {
    if ([string](Get-Value $engineeringChecks 'overall' '') -ne '通过') {
        Add-Error 'engineering_checks.overall 不是“通过”：请先修正进深、效率、电机或力学校核问题。'
    }
}

$forbiddenPattern = '(?i)\bTODO\b|\bTBD\b|未填写|待补充'
if ($raw -match $forbiddenPattern) {
    Add-Error '模型仍包含未完成占位内容。'
}

$summary = [PSCustomObject]@{
    Model = $path
    Project = [string](Get-Value $document 'project_name' '')
    MinimumPositions = $minimumPositions
    RecommendedPositions = if ($null -ne $recommended) { Get-Number $recommended 'positions' } else { 0 }
    RequiredThroughputPerHour = [Math]::Round($requiredRate, 2)
    RecommendedCapacityPerHour = [Math]::Round($recommendedCapacity, 2)
    NMinus1CapacityPerHour = [Math]::Round($nMinus1Capacity, 2)
    MinimumPickingStations = $minimumPickingStations
    Errors = $errors.Count
    Warnings = $warnings.Count
}

$summary | Format-List

if ($errors.Count -gt 0) {
    Write-Host ''
    Write-Host '校验错误：'
    foreach ($message in $errors) {
        Write-Host "  - $message"
    }
}

if ($warnings.Count -gt 0) {
    Write-Host ''
    Write-Host '校验警告：'
    foreach ($message in $warnings) {
        Write-Host "  - $message"
    }
}

if ($errors.Count -gt 0) {
    exit 1
}

Write-Host '设计模型校验通过。'
