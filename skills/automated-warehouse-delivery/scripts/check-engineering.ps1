[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ModelPath,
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

function Add-Check {
    param($List, [string]$Item, [string]$Required, [string]$Actual, [bool]$Pass, [string]$Formula)
    $List.Add([PSCustomObject]@{
        item = $Item
        requirement = $Required
        actual = $Actual
        formula = $Formula
        result = if ($Pass) { '通过' } else { '不通过' }
    }) | Out-Null
}

$script:standardPowers = @(0.75, 1.1, 1.5, 2.2, 3.0, 4.0, 5.5, 7.5, 11.0, 15.0, 18.5, 22.0, 30.0, 37.0, 45.0, 55.0, 75.0)
function Get-StandardPower {
    param([double]$Required)
    foreach ($power in $script:standardPowers) {
        if ($power -ge $Required) { return $power }
    }
    return [Math]::Ceiling($Required / 5.0) * 5.0
}

$modelFull = (Resolve-Path -LiteralPath $ModelPath).Path
$model = [IO.File]::ReadAllText($modelFull, [Text.Encoding]::UTF8) | ConvertFrom-Json

$goods = Get-Value $model 'goods' (New-Object PSObject)
$goodsPallet = Get-Value $goods 'pallet' (New-Object PSObject)
$palletDesign = Get-Value $model 'pallet_design' $null
if ($null -eq $palletDesign) {
    throw '缺少 pallet_design：请先完成托盘设计并写入模型，再运行工程校核。'
}
$designInterface = Get-Value $model 'design_interface' (New-Object PSObject)
$palletInterface = Get-Value $designInterface 'pallet_interface' (New-Object PSObject)
$rackModule = Get-Value $designInterface 'rack_module' (New-Object PSObject)
$stacker = Get-Value $designInterface 'stacker' (New-Object PSObject)
$throughput = Get-Value $model 'throughput' (New-Object PSObject)
$alternatives = @(Convert-ToArray (Get-Value $model 'alternatives'))
$recommendedId = [string](Get-Value $model 'recommended_alternative' '')
$recommended = $alternatives | Where-Object { [string](Get-Value $_ 'id' '') -eq $recommendedId } | Select-Object -First 1
if ($null -eq $recommended) {
    throw "找不到推荐方案 $recommendedId。"
}

$loadKg = Get-Number $goodsPallet 'load_kg'
$ratedLoadKg = Get-Number $stacker 'rated_load_kg'

# 1. 货物进深与货叉校核
$palletLength = Get-Number $palletDesign 'length_mm'
$palletWidth = Get-Number $palletDesign 'width_mm'
$palletDepth = Get-Number $palletDesign 'rack_depth_mm'
$alongBeam = Get-Number $palletDesign 'along_beam_mm'
if ($palletDepth -le 0 -or $alongBeam -le 0) {
    throw 'pallet_design 的 rack_depth_mm 和 along_beam_mm 必须为正数。'
}
if ($palletLength -gt 0 -and $palletWidth -gt 0) {
    $orientationOk = (($palletDepth -eq $palletLength -and $alongBeam -eq $palletWidth) -or ($palletDepth -eq $palletWidth -and $alongBeam -eq $palletLength))
    if (-not $orientationOk) {
        throw "托盘方位不一致：rack_depth_mm × along_beam_mm 必须等于托盘外形尺寸的组合，当前为 $palletDepth × $alongBeam，而托盘为 $palletLength × $palletWidth。"
    }
}
$bayDepth = Get-Number $rackModule 'bay_depth_mm'
if ($bayDepth -le 0) {
    throw '缺少 design_interface.rack_module.bay_depth_mm：请按货物进深计算并写入模型。'
}
$frontClearance = Get-Number $rackModule 'front_clearance_mm' 50
$backClearance = Get-Number $rackModule 'back_clearance_mm' 25
$requiredBayDepth = $palletDepth + $frontClearance + $backClearance
$forkLength = Get-Number $stacker 'fork_length_mm'
if ($forkLength -le 0) {
    throw '缺少 design_interface.stacker.fork_length_mm：请按货物进深计算货叉长度并写入模型。'
}
$forkExtra = Get-Number $stacker 'fork_engagement_extra_mm' 50
$requiredForkLength = $palletDepth + $forkExtra
$aisleWidth = Get-Number $stacker 'aisle_width_mm'
$carriageWidth = Get-Number $stacker 'carriage_width_mm'
$forkStroke = Get-Number $stacker 'fork_stroke_mm'
if ($aisleWidth -le 0 -or $carriageWidth -le 0 -or $forkStroke -le 0) {
    throw '缺少 design_interface.stacker 的 aisle_width_mm、carriage_width_mm 或 fork_stroke_mm：无法校核货叉行程。'
}
if ($aisleWidth -le $carriageWidth) {
    throw "巷道宽度 $aisleWidth mm 必须大于载货台/车体宽度 $carriageWidth mm。"
}
$requiredForkStroke = ($aisleWidth - $carriageWidth) / 2.0 + $palletDepth + $forkExtra
$palletOwnWeight = Get-Number $palletDesign 'weight_kg'
if ($palletOwnWeight -le 0) {
    throw 'pallet_design.weight_kg 必须为正数：额定载荷和力学计算必须计入托盘自重。'
}
$grossUnitKg = $loadKg + $palletOwnWeight
$entryHeight = Get-Number $palletDesign 'entry_height_mm'
$forkOpeningHeight = Get-Number $palletInterface 'fork_opening_height_mm'
$rackLoadKg = Get-Number $palletDesign 'rack_load_kg'
$dynamicLoadKg = Get-Number $palletDesign 'dynamic_load_kg'

$depthChecks = New-Object System.Collections.Generic.List[object]
Add-Check $depthChecks '货格净进深' "≥ $(Format-Number $requiredBayDepth 0) mm（托盘进深 $(Format-Number $palletDepth 0) + 前间隙 $(Format-Number $frontClearance 0) + 后间隙 $(Format-Number $backClearance 0)）" "$(Format-Number $bayDepth 0) mm" ($bayDepth -ge $requiredBayDepth) 'L_bay ≥ D_pallet + c_front + c_back'
Add-Check $depthChecks '货叉有效长度（托持）' "≥ $(Format-Number $requiredForkLength 0) mm（托盘进深 $(Format-Number $palletDepth 0) + 伸入余量 $(Format-Number $forkExtra 0)）" "$(Format-Number $forkLength 0) mm" ($forkLength -ge $requiredForkLength) 'L_fork ≥ D_pallet + c_engage'
Add-Check $depthChecks '货叉最大行程' "≥ $(Format-Number $requiredForkStroke 0) mm（半巷差 ($(Format-Number $aisleWidth 0)-$(Format-Number $carriageWidth 0))/2 + 托盘进深 $(Format-Number $palletDepth 0) + 伸入余量 $(Format-Number $forkExtra 0)）" "$(Format-Number $forkStroke 0) mm" ($forkStroke -ge $requiredForkStroke) 'S_fork ≥ (A_aisle − B_carriage)/2 + D_pallet + c_engage'
Add-Check $depthChecks '叉孔高度' "≥ 托盘进叉高度 $(Format-Number $entryHeight 0) mm" "$(Format-Number $forkOpeningHeight 0) mm" ($forkOpeningHeight -ge $entryHeight) 'h_fork ≥ h_entry'
Add-Check $depthChecks '托盘动载' "≥ 单托货物重量 $(Format-Number $loadKg 0) kg" "$(Format-Number $dynamicLoadKg 0) kg" ($dynamicLoadKg -ge $loadKg) 'Q_dynamic ≥ m_load'
Add-Check $depthChecks '托盘货架载荷' "≥ 单托货物重量 $(Format-Number $loadKg 0) kg" "$(Format-Number $rackLoadKg 0) kg" ($rackLoadKg -ge $loadKg) 'Q_rack ≥ m_load'
Add-Check $depthChecks '堆垛机额定载荷' "≥ 单托毛重 $(Format-Number $grossUnitKg 0) kg（货物 $(Format-Number $loadKg 0) + 托盘自重 $(Format-Number $palletOwnWeight 0)）" "$(Format-Number $ratedLoadKg 0) kg" ($ratedLoadKg -ge $grossUnitKg) 'Q_rated ≥ m_load + m_pallet'
$depthPass = $true
foreach ($check in $depthChecks) { if ($check.result -ne '通过') { $depthPass = $false } }

$depthResult = [PSCustomObject]@{
    pallet_depth_mm = $palletDepth
    along_beam_mm = $alongBeam
    front_clearance_mm = $frontClearance
    back_clearance_mm = $backClearance
    required_bay_depth_mm = $requiredBayDepth
    bay_depth_mm = $bayDepth
    bay_depth_margin_mm = $bayDepth - $requiredBayDepth
    required_fork_length_mm = $requiredForkLength
    fork_length_mm = $forkLength
    fork_length_margin_mm = $forkLength - $requiredForkLength
    aisle_width_mm = $aisleWidth
    carriage_width_mm = $carriageWidth
    required_fork_stroke_mm = [Math]::Round($requiredForkStroke, 1)
    fork_stroke_mm = $forkStroke
    fork_stroke_margin_mm = [Math]::Round(($forkStroke - $requiredForkStroke), 1)
    fork_opening_height_mm = $forkOpeningHeight
    entry_height_mm = $entryHeight
    gross_unit_kg = $grossUnitKg
    checks = $depthChecks.ToArray()
    status = if ($depthPass) { '通过' } else { '不通过' }
}

# 2. 堆垛机效率计算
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

$selection = Get-Value $model 'stacker_crane_selection' $null
$selectedId = [string](Get-Value $selection 'selected_id' '')
$candidates = @(Convert-ToArray (Get-Value $selection 'candidates'))
$selectedCandidate = $candidates | Where-Object { [string](Get-Value $_ 'id' '') -eq $selectedId } | Select-Object -First 1
$cycleTime = Get-Number $recommended 'cycle_time_s'
$cycleSource = '推荐方案 alternatives.cycle_time_s'
if ($null -ne $selectedCandidate) {
    $candidateCycle = Get-Number $selectedCandidate 'cycle_time_s'
    if ($candidateCycle -gt 0) {
        $cycleTime = $candidateCycle
        $cycleSource = "堆垛机选型候选 $selectedId 的参考周期"
    }
}
if ($cycleTime -le 0) {
    throw '缺少有效的堆垛机周期时间 cycle_time_s。'
}
$cycleType = [string](Get-Value $recommended 'cycle_type' 'single')
$palletsPerCycle = if ($cycleType -eq 'dual') { Get-Number $recommended 'pallets_per_cycle' 2 } else { Get-Number $recommended 'pallets_per_cycle' 1 }
if ($palletsPerCycle -le 0) {
    throw '推荐方案的 pallets_per_cycle 必须为正数。'
}
if ($craneCount -le 0) {
    throw '推荐方案的 stacker_cranes 必须为正数。'
}
$grossPerHour = 3600 / $cycleTime * $palletsPerCycle
$singleCapacity = $grossPerHour * $handlingEfficiency * $availability
$totalCapacity = $singleCapacity * $craneCount
$utilization = if ($totalCapacity -gt 0) { $requiredRate / $totalCapacity } else { 0 }
# 运动学周期量级校核：按平均行驶/提升距离、两次货叉动作和固定处理时间估算
$bayPitch = Get-Number $rackModule 'bay_pitch_mm'
$rackLengthM = (Get-Number $recommended 'bays_per_row') * $bayPitch / 1000.0
$avgTravelM = $rackLengthM / 2.0
$avgLiftM = (Get-Number $stacker 'lift_height_m') / 2.0
$travelSpeed = Get-Number $stacker 'travel_speed_m_per_min'
$liftSpeed = Get-Number $stacker 'lift_speed_m_per_min'
$forkSpeed = Get-Number $stacker 'fork_speed_m_per_min'
$handlingTime = Get-Number $stacker 'handling_time_s' 10
$kinematicRef = 0.0
if ($travelSpeed -gt 0 -and $liftSpeed -gt 0 -and $forkSpeed -gt 0) {
    $kinematicRef = 2.0 * ($avgTravelM / $travelSpeed * 60.0 + $avgLiftM / $liftSpeed * 60.0) + 2.0 * (($requiredForkStroke / 1000.0) / $forkSpeed * 60.0) + $handlingTime
}
$kinematicOk = ($kinematicRef -le 0) -or ($cycleTime -ge 0.85 * $kinematicRef)
$nMinus1Capacity = $singleCapacity * [Math]::Max(0, ($craneCount - 1))
$nMinus1Policy = [string](Get-Value $throughput 'n_minus_1_policy' 'full')
$nMinus1Required = Get-Number $throughput 'n_minus_1_required_per_hour' $requiredRate
$nMinus1Ok = $nMinus1Capacity + 0.0001 -ge $nMinus1Required
$efficiencyPass = ($totalCapacity + 0.0001 -ge $requiredRate) -and $kinematicOk -and ($nMinus1Ok -or $nMinus1Policy -eq 'acknowledged')
$efficiencyResult = [PSCustomObject]@{
    cycle_time_s = $cycleTime
    cycle_source = $cycleSource
    cycle_type = $cycleType
    pallets_per_cycle = $palletsPerCycle
    gross_per_hour = [Math]::Round($grossPerHour, 2)
    handling_efficiency = $handlingEfficiency
    availability = $availability
    single_capacity_per_hour = [Math]::Round($singleCapacity, 2)
    crane_count = $craneCount
    total_capacity_per_hour = [Math]::Round($totalCapacity, 2)
    required_rate_per_hour = [Math]::Round($requiredRate, 2)
    utilization = [Math]::Round($utilization, 3)
    surplus_per_hour = [Math]::Round($totalCapacity - $requiredRate, 2)
    surplus_ratio = if ($requiredRate -gt 0) { [Math]::Round(($totalCapacity - $requiredRate) / $requiredRate, 3) } else { 0 }
    kinematic_reference_s = [Math]::Round($kinematicRef, 1)
    kinematic_note = '按平均行驶/提升距离、两次货叉动作及固定处理时间估算，仅用于发现明显不合理的声明周期'
    n_minus_1_capacity_per_hour = [Math]::Round($nMinus1Capacity, 2)
    n_minus_1_required_per_hour = [Math]::Round($nMinus1Required, 2)
    n_minus_1_policy = $nMinus1Policy
    n_minus_1_status = if ($nMinus1Ok) { '通过' } elseif ($nMinus1Policy -eq 'acknowledged') { '已接受降级' } else { '不通过' }
    status = if ($efficiencyPass) { '通过' } else { '不通过' }
}

# 3. 电机选型（仅当明确不含电机时；成套堆垛机默认含电机）
$motorSupply = [string](Get-Value $selection 'motor_supply' '')
if ([string]::IsNullOrWhiteSpace($motorSupply)) {
    $motorSupply = '含电机（默认成套）'
}
$motorItems = @()
$motorError = ''
if ($motorSupply -eq '不含电机') {
    $motorStatus = '需选型（按 RMS 工作制简化计算，最终以厂家选型为准）'
    $motorInputs = Get-Value $selection 'motor_inputs' (New-Object PSObject)
    $travelMass = Get-Number $motorInputs 'travel_moving_mass_kg' ($ratedLoadKg + 2800)
    $liftMass = Get-Number $motorInputs 'lift_moving_mass_kg' ($loadKg + 800)
    $forkMass = Get-Number $motorInputs 'fork_moving_mass_kg' ($loadKg + 100)
    $travelDistance = Get-Number $motorInputs 'travel_distance_m' 30
    $liftStroke = Get-Number $motorInputs 'lift_stroke_m' (Get-Number $stacker 'lift_height_m')
    $accel = Get-Number $motorInputs 'accel_mps2' 0.4
    $liftAccel = Get-Number $motorInputs 'lift_accel_mps2' 0.5
    $rollingMu = Get-Number $motorInputs 'rolling_resistance' 0.02
    $forkMu = Get-Number $motorInputs 'fork_friction' 0.05
    $counterweightRatio = Get-Number $motorInputs 'counterweight_balance_ratio' 0.5
    if ($counterweightRatio -lt 0 -or $counterweightRatio -ge 1) { $counterweightRatio = 0.5 }
    $travelEff = Get-Number $motorInputs 'travel_efficiency' 0.85
    $liftEff = Get-Number $motorInputs 'lift_efficiency' 0.8
    $forkEff = Get-Number $motorInputs 'fork_efficiency' 0.7
    $dutyMargin = Get-Number $motorInputs 'design_margin' 1.1
    $g = 9.81

    # 行走：加速/匀速/减速的 RMS 功率
    $travelSpeed = (Get-Number $stacker 'travel_speed_m_per_min') / 60.0
    $tAccTravel = if ($accel -gt 0) { $travelSpeed / $accel } else { 0.0 }
    $tMoveTravel = if ($travelSpeed -gt 0) { $travelDistance / $travelSpeed } else { 0.0 }
    if ($tMoveTravel -gt 0 -and $tMoveTravel -lt 2.0 * $tAccTravel) { $tAccTravel = $tMoveTravel / 2.0 }
    $tConstTravel = [Math]::Max(0.0, $tMoveTravel - 2.0 * $tAccTravel)
    $FtravelAcc = $travelMass * $accel + $rollingMu * $travelMass * $g
    $FtravelConst = $rollingMu * $travelMass * $g
    $PtravelAcc = $FtravelAcc * $travelSpeed / $travelEff / 1000.0
    $PtravelConst = $FtravelConst * $travelSpeed / $travelEff / 1000.0
    $travelDen = 2.0 * $tAccTravel + $tConstTravel
    if ($travelDen -le 0) { $travelDen = 1.0 }
    $PtravelRms = [Math]::Sqrt((2.0 * [Math]::Pow($PtravelAcc, 2) * $tAccTravel + [Math]::Pow($PtravelConst, 2) * $tConstTravel) / $travelDen)
    $travelRequired = $PtravelRms * $dutyMargin
    $motorItems += [PSCustomObject]@{
        axis = '行走机构'
        force_n = [Math]::Round($FtravelAcc, 1)
        speed_mps = [Math]::Round($travelSpeed, 3)
        efficiency = $travelEff
        shaft_power_kw = [Math]::Round($PtravelRms, 2)
        peak_power_kw = [Math]::Round($PtravelAcc, 2)
        required_power_kw = [Math]::Round($travelRequired, 2)
        selected_power_kw = Get-StandardPower $travelRequired
        motor_type = '变频制动异步电机'
        formula = 'P_rms = √[(2·P_acc²·t_acc + P_const²·t_const)/(2·t_acc+t_const)] × K'
        note = "行走质量 $(Format-Number $travelMass 0) kg，加速度 $(Format-Number $accel 2) m/s²，每次行程 $(Format-Number $travelDistance 0) m；RMS 已计入加减速与匀速段"
    }

    # 升降：计配重与加速
    $liftSpeed = (Get-Number $stacker 'lift_speed_m_per_min') / 60.0
    $tAccLift = if ($liftAccel -gt 0) { $liftSpeed / $liftAccel } else { 0.0 }
    $tMoveLift = if ($liftSpeed -gt 0) { $liftStroke / $liftSpeed } else { 0.0 }
    if ($tMoveLift -gt 0 -and $tMoveLift -lt 2.0 * $tAccLift) { $tAccLift = $tMoveLift / 2.0 }
    $tConstLift = [Math]::Max(0.0, $tMoveLift - 2.0 * $tAccLift)
    $netLiftMass = $liftMass * (1.0 - $counterweightRatio)
    $FliftAcc = $netLiftMass * ($g + $liftAccel)
    $FliftConst = $netLiftMass * $g
    $PliftAcc = $FliftAcc * $liftSpeed / $liftEff / 1000.0
    $PliftConst = $FliftConst * $liftSpeed / $liftEff / 1000.0
    $liftDen = 2.0 * $tAccLift + $tConstLift
    if ($liftDen -le 0) { $liftDen = 1.0 }
    $PliftRms = [Math]::Sqrt((2.0 * [Math]::Pow($PliftAcc, 2) * $tAccLift + [Math]::Pow($PliftConst, 2) * $tConstLift) / $liftDen)
    $liftRequired = $PliftRms * $dutyMargin
    $motorItems += [PSCustomObject]@{
        axis = '升降机构'
        force_n = [Math]::Round($FliftAcc, 1)
        speed_mps = [Math]::Round($liftSpeed, 3)
        efficiency = $liftEff
        shaft_power_kw = [Math]::Round($PliftRms, 2)
        peak_power_kw = [Math]::Round($PliftAcc, 2)
        required_power_kw = [Math]::Round($liftRequired, 2)
        selected_power_kw = Get-StandardPower $liftRequired
        motor_type = '变频制动电机（带编码器与制动器）'
        formula = 'P_rms 按 (m·(1−k)+配重) 的加速/匀速段计算，P_acc = m_net·(g+a)·v/η'
        note = "提升质量 $(Format-Number $liftMass 0) kg，配重平衡率 $(Format-Number ($counterweightRatio * 100) 0)%，提升行程 $(Format-Number $liftStroke 1) m"
    }

    # 货叉：低速伸缩，按匀速摩擦功率估算
    $forkSpeed = (Get-Number $stacker 'fork_speed_m_per_min') / 60.0
    $forkForce = $forkMass * $forkMu * $g
    $forkPower = $forkForce * $forkSpeed / $forkEff / 1000.0
    $forkRequired = $forkPower * $dutyMargin
    $motorItems += [PSCustomObject]@{
        axis = '货叉伸缩机构'
        force_n = [Math]::Round($forkForce, 1)
        speed_mps = [Math]::Round($forkSpeed, 3)
        efficiency = $forkEff
        shaft_power_kw = [Math]::Round($forkPower, 2)
        peak_power_kw = [Math]::Round($forkPower, 2)
        required_power_kw = [Math]::Round($forkRequired, 2)
        selected_power_kw = Get-StandardPower $forkRequired
        motor_type = '减速电机或伺服/液压驱动（按厂家方案）'
        formula = 'P ≈ μ·m·g·v / η × K'
        note = "伸缩质量 $(Format-Number $forkMass 0) kg，货叉行程 $(Format-Number $requiredForkStroke 0) mm"
    }
}
else {
    $motorStatus = '成套供货（默认含电机、变频器与制动器），无需单独选型'
    $motorError = ''
}
$motorsResult = [PSCustomObject]@{
    motor_supply = $motorSupply
    status = $motorStatus
    error = $motorError
    items = @($motorItems)
    note = '功率按简化的 RMS 工作制估算，仅用于方案阶段设备清单和投资估算；最终由厂家按 S3 工作制、转矩-转速曲线、惯量匹配和制动要求选型。'
}

# 4. 货架与堆垛机力学校验（方案级简化校核）
$mechInputs = Get-Value $model 'mechanical_check_inputs' $null
if ($null -eq $mechInputs) {
    throw '缺少 mechanical_check_inputs：请补充货架梁、立柱和堆垛机立柱的截面参数后再校核。'
}
$beam = Get-Value $mechInputs 'rack_beam' $null
$upright = Get-Value $mechInputs 'rack_upright' $null
$mast = Get-Value $mechInputs 'stacker_mast' $null
if ($null -eq $beam -or $null -eq $upright -or $null -eq $mast) {
    throw 'mechanical_check_inputs 必须同时包含 rack_beam、rack_upright 和 stacker_mast。'
}

$beamCount = Get-Number $beam 'beam_count' 2
$beamW = Get-Number $beam 'section_modulus_mm3'
$beamI = Get-Number $beam 'moment_inertia_mm4'
$beamAllow = Get-Number $beam 'allowable_stress_mpa'
$beamE = Get-Number $beam 'elastic_modulus_mpa' 206000
$beamDeflLimit = Get-Number $beam 'deflection_limit_mm'
if ($beamCount -le 0 -or $beamW -le 0 -or $beamI -le 0 -or $beamAllow -le 0 -or $beamDeflLimit -le 0) {
    throw 'rack_beam 的梁数、截面模量、惯性矩、许用应力和挠度限值必须为正数。'
}
# 跨度与荷载必须由货架几何和托盘参数推导，不能手填“自洽”的小值
$palletsPerBayMech = Get-Number $rackModule 'pallets_per_bay' 1
$levelsMech = Get-Number $recommended 'levels'
if ($palletsPerBayMech -le 0 -or $levelsMech -le 0) {
    throw '计算货架力学需要 design_interface.rack_module.pallets_per_bay 与推荐方案 levels 为正数。'
}
$uprightWidthMech = Get-Number $rackModule 'upright_width_mm' 100
$bayPitchMech = Get-Number $rackModule 'bay_pitch_mm'
$beamSpan = $bayPitchMech - $uprightWidthMech
if ($beamSpan -le 0) {
    throw '无法从 bay_pitch_mm 和 upright_width_mm 推导横梁跨度：请补充货架几何参数。'
}
$palletGrossKg = $loadKg + $palletOwnWeight
$beamLoadN = $palletsPerBayMech * $palletGrossKg * 9.81 / $beamCount
$beamMoment = $beamLoadN * $beamSpan / 4.0
$beamStress = $beamMoment / $beamW
$beamDeflection = $beamLoadN * [Math]::Pow($beamSpan, 3) / (48.0 * $beamE * $beamI)
$beamUtilStress = $beamStress / $beamAllow
$beamUtilDefl = $beamDeflection / $beamDeflLimit
$beamUtil = [Math]::Max($beamUtilStress, $beamUtilDefl)
$beamResult = [PSCustomObject]@{
    section = [string](Get-Value $beam 'section' '')
    span_mm = [Math]::Round($beamSpan, 1)
    beam_count = $beamCount
    pallets_per_bay = $palletsPerBayMech
    pallet_gross_kg = [Math]::Round($palletGrossKg, 1)
    load_per_beam_n = [Math]::Round($beamLoadN, 1)
    moment_nmm = [Math]::Round($beamMoment, 0)
    stress_mpa = [Math]::Round($beamStress, 2)
    allowable_stress_mpa = $beamAllow
    deflection_mm = [Math]::Round($beamDeflection, 2)
    deflection_limit_mm = $beamDeflLimit
    utilization = [Math]::Round($beamUtil, 3)
    stress_utilization = [Math]::Round($beamUtilStress, 3)
    deflection_utilization = [Math]::Round($beamUtilDefl, 3)
    formula = 'L = bay_pitch − upright_width；P = pallets_per_bay × (m_load+m_pallet) × g / beam_count；M = P·L/4；σ = M/W；δ = P·L³/(48·E·I)'
    result = if ($beamUtil -le 1.0) { '通过' } else { '不通过' }
}

$upArea = Get-Number $upright 'section_area_mm2'
$upI = Get-Number $upright 'moment_inertia_mm4'
$upL = Get-Number $upright 'effective_length_mm'
$upYield = Get-Number $upright 'yield_strength_mpa'
$upSafety = Get-Number $upright 'safety_factor' 1.5
$upTributary = Get-Number $upright 'tributary_bay_factor' 1.0
if ($upArea -le 0 -or $upI -le 0 -or $upL -le 0 -or $upYield -le 0 -or $upSafety -le 0 -or $upTributary -le 0) {
    throw 'rack_upright 的截面积、惯性矩、计算长度、屈服强度、稳定安全系数和分荷系数必须为正数。'
}
$axialKn = $levelsMech * $palletsPerBayMech * $palletGrossKg * 9.81 / 1000.0 * $upTributary
$upAllowYield = $upYield * $upArea / $upSafety / 1000.0
$upPcr = [Math]::Pow([Math]::PI, 2) * 206000.0 * $upI / ([Math]::Pow($upL, 2)) / 3.0 / 1000.0
$upAllow = [Math]::Min($upAllowYield, $upPcr)
$upUtil = $axialKn / $upAllow
$uprightResult = [PSCustomObject]@{
    section = [string](Get-Value $upright 'section' '')
    axial_load_kn = [Math]::Round($axialKn, 1)
    levels = $levelsMech
    pallets_per_bay = $palletsPerBayMech
    pallet_gross_kg = [Math]::Round($palletGrossKg, 1)
    tributary_bay_factor = $upTributary
    allowable_yield_kn = [Math]::Round($upAllowYield, 1)
    allowable_buckling_kn = [Math]::Round($upPcr, 1)
    allowable_load_kn = [Math]::Round($upAllow, 1)
    utilization = [Math]::Round($upUtil, 3)
    formula = 'N = levels × pallets_per_bay × (m_load+m_pallet) × g × 分荷系数；N_allow = min(f_y·A/γ, π²·E·I/(K·L)²/3)'
    result = if ($upUtil -le 1.0) { '通过' } else { '不通过' }
}

$mastH = Get-Number $mast 'mast_height_m'
$mastMass = Get-Number $mast 'moving_mass_kg'
$mastAccel = Get-Number $mast 'accel_mps2'
$mastW = Get-Number $mast 'section_modulus_mm3'
$mastAllow = Get-Number $mast 'allowable_stress_mpa'
$mastGuideFactor = Get-Number $mast 'top_guide_moment_factor' 0.25
if ($mastH -le 0 -or $mastMass -le 0 -or $mastAccel -le 0 -or $mastW -le 0 -or $mastAllow -le 0 -or $mastGuideFactor -le 0) {
    throw 'stacker_mast 的高度、运动质量、加速度、截面模量、许用应力和顶部导向弯矩系数必须为正数。'
}
$mastForce = $mastMass * $mastAccel
$mastMoment = $mastForce * $mastH * 1000.0 * $mastGuideFactor
$mastStress = $mastMoment / $mastW
$mastUtil = $mastStress / $mastAllow
$mastResult = [PSCustomObject]@{
    section = [string](Get-Value $mast 'section' '')
    mast_height_m = $mastH
    moving_mass_kg = $mastMass
    accel_mps2 = $mastAccel
    top_guide_moment_factor = $mastGuideFactor
    inertia_force_n = [Math]::Round($mastForce, 1)
    base_moment_knm = [Math]::Round($mastMoment / 1000000.0, 2)
    stress_mpa = [Math]::Round($mastStress, 2)
    allowable_stress_mpa = $mastAllow
    utilization = [Math]::Round($mastUtil, 3)
    formula = 'F = m·a；顶部导轮分担水平力，按压向导轮约束折减 M = κ·F·H（κ 默认 0.25），σ = M/W；须厂家复核'
    result = if ($mastUtil -le 1.0) { '通过' } else { '不通过' }
}

$mechPass = ($beamResult.result -eq '通过' -and $uprightResult.result -eq '通过' -and $mastResult.result -eq '通过')
$mechanicalResult = [PSCustomObject]@{
    rack_beam = $beamResult
    rack_upright = $uprightResult
    stacker_mast = $mastResult
    status = if ($mechPass) { '通过' } else { '不通过' }
    note = '方案级简化校核，仅用于概念设计筛选；施工图阶段须由结构工程师按现行规范、地震/风载和厂家截面资料复核。'
}

$overallPass = $depthPass -and $efficiencyPass -and $mechPass
$report = [PSCustomObject]@{
    depth = $depthResult
    crane_efficiency = $efficiencyResult
    motors = $motorsResult
    mechanical = $mechanicalResult
    overall = if ($overallPass) { '通过' } else { '不通过' }
}

Write-Host '货物进深与货叉校核：'
$depthChecks | Format-Table item, requirement, actual, result -AutoSize | Out-String -Width 240 | Write-Host
Write-Host ("结论：{0}" -f $depthResult.status)
Write-Host ''
Write-Host '堆垛机效率计算：'
Write-Host ("  周期 {0} s（{1}，{2}，每循环 {3} 托）；运动学参考 {4} s；单机 {5} 托/小时；{6} 台合计 {7} 托/小时；需求 {8} 托/小时；利用率 {9}%；N-1 能力 {10} 托/小时（{11}）" -f (Format-Number $efficiencyResult.cycle_time_s 0), $efficiencyResult.cycle_source, $efficiencyResult.cycle_type, $efficiencyResult.pallets_per_cycle, (Format-Number $efficiencyResult.kinematic_reference_s 1), (Format-Number $efficiencyResult.single_capacity_per_hour 2), $efficiencyResult.crane_count, (Format-Number $efficiencyResult.total_capacity_per_hour 2), (Format-Number $efficiencyResult.required_rate_per_hour 2), (Format-Number ($efficiencyResult.utilization * 100) 1), (Format-Number $efficiencyResult.n_minus_1_capacity_per_hour 2), $efficiencyResult.n_minus_1_status)
Write-Host ("结论：{0}" -f $efficiencyResult.status)
Write-Host ''
Write-Host '堆垛机电机配置：'
if ($motorError) {
    Write-Host ("  {0}" -f $motorError)
}
elseif ($motorItems.Count -gt 0) {
    $motorItems | Select-Object axis, force_n, speed_mps, shaft_power_kw, required_power_kw, selected_power_kw, motor_type | Format-Table -AutoSize | Out-String -Width 240 | Write-Host
}
else {
    Write-Host ("  {0}" -f $motorStatus)
}
Write-Host ''
Write-Host '货架与堆垛机力学校验：'
$mechRows = @(
    [PSCustomObject]@{ object = '货架横梁'; check = "σ $(Format-Number $beamResult.stress_mpa 2) MPa / $(Format-Number $beamResult.allowable_stress_mpa 0) MPa；δ $(Format-Number $beamResult.deflection_mm 2) / $(Format-Number $beamResult.deflection_limit_mm 1) mm"; utilization = $beamResult.utilization; result = $beamResult.result },
    [PSCustomObject]@{ object = '货架立柱'; check = "N $(Format-Number $uprightResult.axial_load_kn 1) kN / 许用 $(Format-Number $uprightResult.allowable_load_kn 1) kN"; utilization = $uprightResult.utilization; result = $uprightResult.result },
    [PSCustomObject]@{ object = '堆垛机立柱'; check = "σ $(Format-Number $mastResult.stress_mpa 2) MPa / $(Format-Number $mastResult.allowable_stress_mpa 0) MPa；M $(Format-Number $mastResult.base_moment_knm 2) kN·m"; utilization = $mastResult.utilization; result = $mastResult.result }
)
$mechRows | Format-Table object, check, utilization, result -AutoSize | Out-String -Width 240 | Write-Host
Write-Host ("结论：{0}。{1}" -f $mechanicalResult.status, $mechanicalResult.note)
Write-Host ''
Write-Host ("工程校核总体结论：{0}" -f $report.overall)

if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
    $fullOutput = [IO.Path]::GetFullPath($OutputPath)
    [IO.File]::WriteAllText($fullOutput, ($report | ConvertTo-Json -Depth 20), (New-Object Text.UTF8Encoding($false)))
    Write-Host "工程校核报告已写入：$fullOutput"
}

if ($Apply) {
    $model | Add-Member -NotePropertyName 'engineering_checks' -NotePropertyValue $report -Force
    [IO.File]::WriteAllText($modelFull, ($model | ConvertTo-Json -Depth 30), (New-Object Text.UTF8Encoding($false)))
    Write-Host "工程校核结果已写回模型：$modelFull"
}

if (-not $overallPass) {
    exit 1
}
