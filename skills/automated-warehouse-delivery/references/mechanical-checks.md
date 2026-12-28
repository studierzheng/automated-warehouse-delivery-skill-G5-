# 货架与堆垛机力学校核

本文件提供概念设计阶段的**简化力学筛查**，用于判断方案是否存在明显强度、刚度或稳定问题，不能替代结构工程师或厂家的施工图计算。实际项目必须要求货架与堆垛机厂家提供正式计算书；本文件的作用是把明显不合理的截面/排布在概念阶段筛出来。

## 1. 原则

- 荷载和几何必须从模型推导，不允许手填一个与层数、载重、货位节距无关的“小轴力”或“小跨度”来让校核通过。
- 截面参数（`section_modulus_mm3`、`moment_inertia_mm4`、`section_area_mm2` 等）必须来自型材样本或厂家资料，不能凭感觉填；来源不明时标为待确认。
- 许用应力、稳定安全系数、挠度限值由项目规范/结构专业给定；本文件给出的数值只能作为概念阶段假设，并在模型中说明。
- 无法取得截面参数时，不得伪造“通过”，应把校核列为待确认事项和风险。

## 2. 模型输入

```json
"mechanical_check_inputs": {
  "rack_beam": {
    "section": "冷弯 C 型钢 C140×60×20×4（示意）",
    "beam_count": 2,
    "section_modulus_mm3": 62000,
    "moment_inertia_mm4": 4300000,
    "allowable_stress_mpa": 165,
    "elastic_modulus_mpa": 206000,
    "deflection_limit_mm": 5.5
  },
  "rack_upright": {
    "section": "100×80×5 矩形管（示意）",
    "effective_length_mm": 1900,
    "section_area_mm2": 1700,
    "moment_inertia_mm4": 1600000,
    "yield_strength_mpa": 235,
    "safety_factor": 1.5,
    "tributary_bay_factor": 1.0
  },
  "stacker_mast": {
    "section": "双柱箱形 200×150×6（示意）",
    "mast_height_m": 21.3,
    "moving_mass_kg": 2800,
    "accel_mps2": 0.4,
    "section_modulus_mm3": 520000,
    "allowable_stress_mpa": 165,
    "elastic_modulus_mpa": 206000,
    "top_guide_moment_factor": 0.25
  }
}
```

字段说明：

| 对象 | 字段 | 含义 |
|---|---|---|
| 货架横梁 | `beam_count` | 每货位参与受力的横梁数（通常 2） |
| | `section_modulus_mm3` / `moment_inertia_mm4` | 单根横梁截面模量与惯性矩 |
| | `allowable_stress_mpa` | 横梁许用应力（已含安全系数） |
| | `deflection_limit_mm` | 跨中挠度限值（如 L/200，按项目规范） |
| 货架立柱 | `effective_length_mm` | 计算长度（按支撑条件） |
| | `section_area_mm2` / `moment_inertia_mm4` | 截面面积与惯性矩 |
| | `yield_strength_mpa` / `safety_factor` | 屈服强度与稳定安全系数 |
| | `tributary_bay_factor` | 单根立柱承担的开间比例（中间柱一般 1.0，端柱/共享柱按布置取 0.5~1.0） |
| 堆垛机立柱 | `mast_height_m` | 立柱高度（m） |
| | `moving_mass_kg` / `accel_mps2` | 运动质量与加速度（用于惯性力） |
| | `section_modulus_mm3` / `allowable_stress_mpa` | 立柱截面模量与许用应力 |
| | `top_guide_moment_factor` | 顶部导轮约束下柱底弯矩折减系数（默认 0.25，须厂家确认） |

几何与荷载来源（全部由模型推导，不手填）：

- 横梁跨度 `L = rack_module.bay_pitch_mm − rack_module.upright_width_mm`；
- 每根横梁荷载 `P = rack_module.pallets_per_bay × (goods.pallet.load_kg + pallet_design.weight_kg) × g / beam_count`；
- 货架立柱轴力 `N = 推荐方案 levels × pallets_per_bay × (load_kg + pallet weight) × g × tributary_bay_factor / 1000`（kN）。

## 3. 计算公式

### 3.1 货架横梁

按跨中集中荷载的保守简化（实际为托盘纵梁两点加载，施工图应按厂家荷载图复核）：

- 跨度：`L = bay_pitch − upright_width`
- 单根横梁荷载：`P = pallets_per_bay × (m_load + m_pallet) × g ÷ beam_count`
- 最大弯矩：`M = P × L ÷ 4`
- 弯曲应力：`σ = M ÷ W`
- 跨中挠度：`δ = P × L³ ÷ (48 × E × I)`
- 判定：`σ ≤ σ_allow` 且 `δ ≤ δ_limit`；利用率取应力利用率与挠度利用率的大者。

以样例为例：`pallets_per_bay=2`、`P≈8.19 kN`、`L≈2.896 m`、`W=62,000 mm³`，应力约 95.7 MPa（许用 165 MPa），挠度约 4.68 mm（限值 5.5 mm），控制项是挠度（利用率约 85%）。若沿用单托、1.2 m 跨度的算法，会得到约 17% 的虚假低利用率。

### 3.2 货架立柱

- 轴力：`N = levels × pallets_per_bay × (m_load + m_pallet) × g × k_tributary`
- 强度许用：`N_y = f_y × A ÷ γ_safety`
- 欧拉临界：`N_cr = π² × E × I ÷ (K × L)² ÷ 3`（稳定安全系数取 3）
- 许用轴力：`N_allow = min(N_y, N_cr)`
- 判定：`N ≤ N_allow`，利用率 `N / N_allow ≤ 1`。

实际货架立柱还受偏心弯矩、水平地震/撞击和连续多跨影响，须由货架厂家和结构工程师复核。

### 3.3 堆垛机立柱

- 惯性力：`F = m_moving × a`
- 顶部导轮约束下，水平惯性力由顶部导向和底部共同承担，不能按悬臂 `M = F·H` 全算到柱底；按 `M = κ × F × H` 估算，`κ` 默认 0.25（顶部导向弯矩折减系数），须由厂家结构计算确认。
- 弯曲应力：`σ = M ÷ W`
- 判定：`σ ≤ σ_allow`。
- 未计风载、地震、冲击系数和立柱轴压组合；本项只用于方案级量级判断，正式设计必须采用厂家结构计算书或有限元分析，不得写成结构审查通过。

## 4. 执行与结果

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$skillDir/scripts/check-engineering.ps1" -ModelPath $modelPath -Apply
```

- 脚本从模型推导跨度、梁荷载、立柱轴力、堆垛机惯性力，计算进深、堆垛机效率、N-1、电机功率和上述三项力学指标，并把结果写入 `engineering_checks`。
- 任一力学项利用率大于 1 时，总体结论为“不通过”，退出码非 0；必须修正截面、跨度、层高或托盘载荷后再生成交付书。
- 交付书附录 A 会生成“货架与堆垛机力学校核”表，列计算结果、限值、利用率和结论，并附边界说明。

## 5. 写作要求

- 表格后必须加一句边界说明：“方案级简化校核，仅用于概念设计筛选；施工图阶段须由结构工程师按现行规范、地震/风载和厂家截面资料复核，并要求厂家提供正式计算书。”
- 截面参数来源写入模型或假设；若不是来自样本，须列为开放问题。
- 不得把简化校核写成“结构安全已通过审查”。
