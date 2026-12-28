# 堆垛机选型、货物进深与电机

本文件在需求通过门槛后读取。覆盖：货物进深/货叉行程校核、堆垛机型号/配置比选、电机是否随主机供货及补选、堆垛机效率与 N-1 校核。任何候选参数必须来自厂家样本、技术协议或明确标注的示例假设，不得凭记忆编造型号。

## 1. 货物进深与货叉行程

定义：

- `D_p` = 托盘沿货架进深方向的尺寸（`pallet_design.rack_depth_mm`），不是随意取长边或短边。
- `B` = 托盘沿横梁方向的尺寸（`pallet_design.along_beam_mm`）。
- `L_bay` = 货格净进深（`design_interface.rack_module.bay_depth_mm`）。
- `A_aisle` = 巷道净宽（`design_interface.stacker.aisle_width_mm`）。
- `B_car` = 载货台/车体最宽处（`design_interface.stacker.carriage_width_mm`）。
- `S_fork` = 货叉最大伸出/缩回行程（`design_interface.stacker.fork_stroke_mm`）。

计算：

- 单深位货格：`L_bay ≥ D_p + c_front + c_back`。无厂家资料时 `c_front = 50 mm`、`c_back = 25 mm` 仅作为初始假设并写入模型。
- 双深位/双伸位：`L_bay ≥ 2 × D_p + c_front + c_back + c_mid`；双伸位另需校核货叉最长行程和倒库逻辑，不得按单深位公式直接乘 2 当结论。
- 货叉最大行程必须覆盖从载货台中心越过半条巷道到托盘最远端的距离：
  `S_fork ≥ (A_aisle − B_car) / 2 + D_p + c_engage`，`c_engage` 默认 50 mm。
  只用 `L_fork ≥ D_p + 50` 会漏掉半巷宽和载货台宽度差，属于不闭合校核。
- 货叉托持长度另需 `L_fork ≥ D_p + c_engage`（`fork_length_mm` 为货叉本身托持段长度，不是伸缩行程）。
- 叉孔：`fork_opening_height_mm ≥ pallet_design.entry_height_mm`；同时校核货叉厚度、叉孔宽度和货叉外宽。
- 额定载荷必须计入托盘自重：`堆垛机/托盘接口/输送机额定载荷 ≥ goods.pallet.load_kg + pallet_design.weight_kg`。
- 货位节距还必须能排下：`bay_pitch_mm ≥ pallets_per_bay × along_beam_mm + 2 × side_clearance_mm + upright_width_mm`。
- 层高还必须能放下含货单元：`level_pitch_mm ≥ goods.pallet.height_mm（含货最大高度）+ top_clearance_mm`。

模型字段：

- `pallet_design.rack_depth_mm`、`pallet_design.along_beam_mm` 必须是托盘外廓长/宽的某一种组合。
- `design_interface.rack_module`：`bay_depth_mm`、`front_clearance_mm`、`back_clearance_mm`、`pallets_per_bay`、`upright_width_mm`。
- `design_interface.stacker`：`aisle_width_mm`、`carriage_width_mm`、`fork_length_mm`、`fork_stroke_mm`、`fork_engagement_extra_mm`。

## 2. 堆垛机型号/配置比选

### 2.1 配置维度

| 维度 | 选项 | 主要权衡 |
|---|---|---|
| 柱型 | 单柱 / 双柱 | 单柱便宜、巷道窄；双柱刚度好、适合高提升和高加速度 |
| 伸位 | 单伸位 / 双伸位 | 双伸位节省巷道、提高库容；但外侧货位需倒库、节拍慢、定位复杂 |
| 载货台 | 单载货台 / 双载货台 | 双载货台可提高连续作业能力；结构、控制复杂度和巷道要求更高 |
| 速度等级 | 标准 / 高速 | 高速提高吞吐但造价、基础、能耗更高 |
| 循环类型 | 单循环 / 复合循环 | 单循环单托；复合循环一存一取，按 2 托/循环计能力，周期更长 |

### 2.2 候选目录与筛选

内置目录 `assets/stacker-crane-catalog.json` 是**示例配置库**：型号名称为配置类型占位，不是真实厂家型号或报价。正式项目必须用厂家样本或技术协议替换 `models` 中的记录，并在 `source` 写清出处；需要真实型号时先检索或向甲方索取公开样本，不得编造型号或参数。

目录每条记录至少包含：`rated_load_kg`、`max_lift_height_m`、`travel_speed_m_per_min`、`lift_speed_m_per_min`、`fork_speed_m_per_min`、`cycle_time_s`、`cycle_type`、`pallets_per_cycle`、`max_fork_stroke_mm`、`aisle_width_mm`、`pros`、`cons`、`source`。

运行筛选：

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$skillDir/scripts/select-stacker-crane.ps1" -ModelPath $modelPath -OutputPath $selectionReportPath
```

过滤条件：

- `rated_load_kg ≥ 需求额定载荷`（需求额定载荷应覆盖货物+托盘自重，见第 1 节）
- `max_lift_height_m ≥ 需求提升高度`
- `max_fork_stroke_mm ≥ 所需货叉行程`
- 按当前台数计算的合计能力 ≥ 综合设计率

输出可选候选、被排除项及原因，并给出每个候选的**优点、缺点、参考周期、单机能力、余量**与来源。加 `-Apply` 写回 `stacker_crane_selection.candidates`；未选择时 `selection_status = "待用户选择"`。

### 2.3 必须让用户选择

1. 列出所有可选候选（通常 ≥ 2 个），给关键参数、周期、能力、优缺点。
2. 无候选满足时报告最小缺口（载荷、提升高度、货叉行程或吞吐），提出增台、改配置或放宽条件的选项。
3. 只有一个候选满足时，说明排除原因，请用户确认后再采用。
4. 用户选定后写回 `selected_id`、`selected_model`、`selected_cycle_time_s`、`selection_status = "已选择"`；未选择前不生成最终交付书。
5. 候选参数必须有来源；示例目录不能写成承诺。

## 3. 电机供货范围

完整供货的堆垛机通常已包含行走、升降、货叉电机及变频器、制动器、编码器，采购时按整套设备验收即可。因此：

- `stacker_crane_selection.motor_supply` 默认按“含电机”处理；缺失时不阻断校验，只在 `check-engineering.ps1` 中按成套供货处理。
- 只有以下情况才明确填 `不含电机` 并做电机选型：旧设备改造沿用旧电机、甲方自行采购电机/驱动、分标段采购、课程要求自行设计电机。
- 填 `不含电机` 时，按第 3.1 节计算并把电机、驱动器、制动器计入设备清单和投资。
- 填 `含电机` 时，交付书只写供货边界、接口参数和验收要求。

### 3.1 电机功率简化计算（RMS 工作制）

不要用“最大加速度 × 最高速度”直接选电机；应按典型工作循环的等效 RMS 功率，并明确配重和加速度。

输入写在 `stacker_crane_selection.motor_inputs`：

- `travel_moving_mass_kg`：行走运动质量（堆垛机自重+载货台+额定载荷+托盘），不要只填载荷；默认 `额定载荷 + 2800 kg`。
- `lift_moving_mass_kg`：提升总质量（货物+托盘+载货台），默认 `单托载重 + 800 kg`。
- `fork_moving_mass_kg`：货叉伸缩质量，默认 `单托载重 + 100 kg`。
- `travel_distance_m`：典型单程行驶距离（默认 30 m，取巷道有效长度的量级）。
- `lift_stroke_m`：典型提升行程（默认 `stacker.lift_height_m`）。
- `accel_mps2`、`lift_accel_mps2`：行走/升降加速度（默认 0.4 / 0.5 m/s²）。
- `rolling_resistance`（0.02）、`fork_friction`（0.05）。
- `counterweight_balance_ratio`：升降配重平衡率（默认 0.5，按厂家方案修正）。
- 各机构效率默认 0.85 / 0.8 / 0.7；`design_margin` 默认 1.1。

计算：

- 行走：`t_acc = v/a`，`t_move = D/v`，`t_const = max(0, t_move − 2·t_acc)`。
  `P_acc = (m·a + μ·m·g)·v / η`，`P_const = μ·m·g·v / η`。
  `P_rms = sqrt((2·P_acc²·t_acc + P_const²·t_const) / (2·t_acc + t_const))`，需求功率 `P_req = P_rms × K`。
- 升降：`v` 为提升速度；`t_acc = v/a_lift`，`t_move = H/v`；`m_net = m_lift × (1 − k_counterweight)`。
  `P_acc = m_net·(g + a_lift)·v / η`，`P_const = m_net·g·v / η`；同样按 `2·t_acc + t_const` 求 RMS，`P_req = P_rms × K`。
- 货叉：低速伸缩，按 `P ≈ μ_f·m·g·v / η × K` 估算，最终以厂家伺服/液压方案为准。
- 按标准功率档（0.75、1.1、1.5、2.2、3、4、5.5、7.5、11、15、18.5、22、30、37、45、55、75 kW）向上选取。
- 最终必须由厂家按 S3 工作制、转矩-转速曲线、惯量匹配、制动扭矩和变频器容量确认；简化结果只用于设备清单与投资估算。

## 4. 效率、周期与 N-1

- 综合设计率 `R_design = max(R_in, R_out, (R_in + R_out) × s) × (1 + margin)`。
- 每循环托盘数：`single` 单循环按 `pallets_per_cycle = 1`，`dual` 复合循环（一存一取）按 2；未写 `cycle_type` 的旧模型按单循环 1 处理。
- 单机有效能力 `C_single = 3600 / T_cycle × pallets_per_cycle × η_handling × availability`。
- 合计能力 `C_total = C_single × N_cranes`；利用率 `U = R_design / C_total`。
- N-1 能力 `C_{N-1} = C_single × (N_cranes − 1)`。默认 `throughput.n_minus_1_policy = "full"`，要求 N-1 仍覆盖设计率；如甲方明确接受降级运行，可设 `n_minus_1_required_per_hour` 和 `n_minus_1_policy = "acknowledged"`，并在交付书写明降级状态与隔离方案。
- 周期时间不能是拍脑袋的目录常量，应与巷道长度、提升高度和速度量级一致。`check-engineering.ps1` 用平均行驶距离（货格排长/2）、平均提升高度（提升高度/2）、两次货叉动作和固定处理时间估算“运动学参考周期”；声明周期低于参考值 85% 时判不通过，低于参考值时需说明依据。
- `stacker_cranes` 必须等于巷道数（`rack_rows / 2`，一机一巷）；如采用转轨等特殊布置，需单独论证并在模型说明中人工复核。

## 5. 模型字段与执行顺序

```json
{
  "stacker_crane_selection": {
    "motor_supply": "不含电机",
    "selected_id": "SC-D1200",
    "candidates": [],
    "motor_inputs": {
      "travel_moving_mass_kg": 2800,
      "lift_moving_mass_kg": 1600,
      "fork_moving_mass_kg": 900,
      "travel_distance_m": 30,
      "lift_stroke_m": 19.6,
      "accel_mps2": 0.4,
      "lift_accel_mps2": 0.5,
      "rolling_resistance": 0.02,
      "fork_friction": 0.05,
      "counterweight_balance_ratio": 0.5,
      "travel_efficiency": 0.85,
      "lift_efficiency": 0.8,
      "fork_efficiency": 0.7,
      "design_margin": 1.1
    }
  }
}
```

方案字段补充：每个 `alternatives` 项需含 `pallets_per_bay`、`cycle_type`、`pallets_per_cycle`；`positions = rack_rows × levels × bays_per_row × pallets_per_bay`。

执行顺序：

1. 在模型中补充托盘、货架几何与堆垛机接口字段（见 `pallet-design-and-dwg.md`）。
2. 运行 `select-stacker-crane.ps1 -Apply` 得到候选列表。
3. 向用户展示候选项及优缺点，等用户选择后写回 `selected_id` 等字段。
4. 运行 `check-engineering.ps1 -ModelPath $modelPath -Apply`，检查进深、行程、效率、N-1、电机和力学结果。
