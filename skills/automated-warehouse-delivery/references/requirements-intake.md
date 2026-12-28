# 需求采集与门槛

本文件用于读取甲方需求书、建立 `design-model.json` 和决定何时可以进入方案设计。

## 1. 提取原则

- 保留需求原文中的项目边界、单位、时间口径和例外条件。把“日需求”与“峰值小时需求”分开，把“年均库存”与“峰值库存”分开。
- 每条需求分配稳定编号，例如 `R-01`。记录来源章节或“甲方答复”。找不到来源的数值属于设计假设，不能伪装成甲方要求。
- 统一为公制。摘要中用 SI 单位，计算字段中必须写明单位；不要在同一个字段混用件、箱、托、吨。
- 表格优先级高于正文摘要。正文与表格冲突时列为关键矛盾，不能自行择一。
- 图纸、图片和扫描页无法可靠读取时，请用户补充文字数据。不要从模糊图片猜测场地尺寸、物流流向或设备参数。
- 单独摘录**物流流向**和**货物尺寸**的原文出处：入库侧、出库侧、场地出入口/道路、单向或双向、先进先出要求、是否跨层跨区；以及搬运单元和单件的长、宽、高、重量、堆叠或卷装方式。需求书没写、写得含糊或前后矛盾时，直接进入第 3 节问题清单，不得按“常规做法”推定。

## 2. 字段契约

模型顶层至少包含以下字段。数组可为空，但字段本身应存在并解释为空的原因。

```json
{
  "document": {},
  "project": {},
  "basis": {},
  "requirements": [],
  "goods": {},
  "inventory": {},
  "throughput": {},
  "site": {},
  "alternatives": [],
  "recommended_alternative": "",
  "design_interface": {},
  "layout": {},
  "equipment": [],
  "software": {},
  "operations": {},
  "safety": {},
  "investment": {},
  "schedule": [],
  "risks": [],
  "assumptions": [],
  "open_issues": [],
  "narrative": {}
}
```

### document

`project_name`、`document_number`、`customer`、`contractor`、`version`、`date`、`confidentiality`。

### project

`background`、`objectives`、`scope_in`、`scope_out`、`success_criteria`。目标应可验收，避免只写“提高效率”。

### basis

`customer_inputs`、`standards`、`company_rules`、`design_notes`。标准使用对象数组，字段为 `code`、`name`、`version_status`、`application`。只列能确认适用性的标准；不确定的写成待校核项。

### requirements

每项包含 `id`、`category`、`source`、`requirement`、`design_response`、`acceptance`、`status`。`status` 取 `响应`、`偏差` 或 `待确认`。

### goods / inventory / throughput

`goods`：`sku_count`、`abc_note`、`pallet`、`handling_unit`、`special_conditions`、`items`。`pallet` 至少包含 `length_mm`、`width_mm`、`height_mm`、`load_kg`。存在多种搬运单元或尺寸差异显著的品类时，必须在 `handling_unit` 说明各单元类型，并在 `goods.items[]` 中逐组补充 `length_mm`、`width_mm`、`height_mm`、`load_kg`、`stacking`（堆叠/卷装方式），不能用一种托盘规格代表全部货物。

`inventory`：`peak_pallets`、`average_pallets`、`growth_rate`、`occupancy_target`、`empty_ratio_target`、`calculated_positions`、`position_basis`。

`throughput`：`inbound_peak_per_hour`、`outbound_peak_per_hour`、`simultaneous_factor`、`design_margin`、`availability`、`picking_lines_peak_per_hour`、`line_processing_seconds`、`station_utilization`、`inbound_annual`、`outbound_annual`、`acceptance`。

`picking_lines_peak_per_hour` 与 `line_processing_seconds` 仅在项目含拆零/拣选作业时同时给出正数；整托出入库、不拆零的项目同时省略（或置 0），模型不计算拣选站，交付书不生成拣选站能力表。只给出其中一项视为需求不完整，校验报错。

### site / layout

`site`：`clear_length_m`、`clear_width_m`、`clear_height_m`、`floor_load_kpa`、`inbound_side`、`outbound_side`、`columns`、`access_constraints`、`environment`。`inbound_side` 与 `outbound_side` 必填，记录货物入库侧和出库侧（东/南/西/北或图纸方位）；`access_constraints` 至少一条，记录场地出入口、道路/月台、消防车道等限制。两者缺失时校验报错，必须先向甲方追问，不得默认。

`design_interface`：`pallet_interface`、`rack_module`、`stacker`、`conveyor`、`civil`、`drawing_notes`。这是设备安装和交接的控制真值，而非厂商报价清单。

- `pallet_interface`：`rated_load_kg`、`fork_opening_height_mm`、`fork_direction`、`sensor_detection`。
- `rack_module`：`bay_pitch_mm`、`level_pitch_mm`、`horizontal_clearance_mm`、`side_clearance_mm`、`top_clearance_mm`、`sprinkler_clearance_mm`、`rack_height_m`、`roof_clearance_m`、`bay_depth_mm`、`pallets_per_bay`、`upright_width_mm`。
- `stacker`：`rated_load_kg`、`lift_height_m`、`travel_speed_m_per_min`、`lift_speed_m_per_min`、`fork_speed_m_per_min`、`aisle_width_mm`、`carriage_width_mm`、`fork_length_mm`、`fork_stroke_mm`、`fork_engagement_extra_mm`、`aisle_safety_clearance_mm`、`end_stop_clearance_mm`。
- `conveyor`：`surface_height_mm`、`speed_m_per_min`、`rated_load_kg`、`capacity_per_hour`、`chain_count`。
- `civil`：`floor_flatness`、`settlement_limit`、`foundation_interface`。
- `drawing_notes`：至少包含方向、节点能力、电机/制动、定位基准和消防接口要求。

`layout`：`origin_note`、`areas`、`flows`。每个区域包含 `name`、`x_m`、`y_m`、`width_m`、`depth_m`、`purpose`；每个流程包含 `name`、`from`、`to`、`direction`。坐标从场地西南角起算。`flows[].from` 和 `flows[].to` 必须逐字等于某个 `areas[].name`，否则校验报错、布局图不绘制该箭头。

### solution / operations

每个候选方案包含：`id`、`name`、`description`、`rack_rows`、`levels`、`bays_per_row`、`pallets_per_bay`、`positions`、`stacker_cranes`、`cycle_type`（`single` 单循环 / `dual` 复合循环）、`pallets_per_cycle`、`picking_stations`、`conveyor_capacity_per_hour`、`cycle_time_s`、`handling_efficiency`、`availability`、`capex_cny`、`score`、`selection`。`positions = rack_rows × levels × bays_per_row × pallets_per_bay`；`rack_rows` 为偶数、每两排一条巷道、每条巷道一台堆垛机（`stacker_cranes = rack_rows / 2`）。`picking_stations` 只在项目有拣选需求时需要；整托不拆零项目可省略或填 0，不得为通过校验虚构拣选站。

`operations`：`shifts`、`staffing`、`receiving`、`inspection`、`putaway`、`picking`、`replenishment`、`shipping`、`returns`、`cycle_count`、`exceptions`。

### narrative

为以下键提供字符串数组：`executive_summary`、`project_overview`、`design_basis`、`requirement_analysis`、`data_analysis`、`capacity_design`、`throughput_design`、`solution_selection`、`equipment_design`、`layout_design`、`process_design`、`software_design`、`safety_design`、`implementation`、`investment`、`acceptance`、`risk_management`。

### 托盘、堆垛机与工程校核（深化阶段）

- `pallet_design`：托盘类型、材质、外廓、`rack_depth_mm`、`along_beam_mm`、动/静/货架载荷、进叉高度、叉孔宽度、顶底板厚度、支承方式等；字段见 `pallet-design-and-dwg.md`。
- `stacker_crane_selection`：`motor_supply`（`含电机`/`不含电机`）、`selected_id`、`selected_model`、`candidates`、`motor_inputs`；字段见 `stacker-crane-motor-selection.md`。
- `mechanical_check_inputs`：货架横梁、货架立柱、堆垛机立柱的截面与荷载参数；字段见 `mechanical-checks.md`。
- `engineering_checks`：由 `check-engineering.ps1 -Apply` 写入的进深、效率、电机和力学结果；不要手填覆盖，改输入后重新运行脚本。

每段应引用模型中的具体数据和取舍理由。不要用同一段泛化文字填充多个章节。

## 3. 需求门槛

### P0：缺失、矛盾或不确定即停止

- 项目边界、主要业务流程和**物流流向**：货物从哪一侧或哪个出入口入库、从哪一侧出库、场地出入口与道路方向、单向或双向、是否要求先进先出、是否跨层或跨区转运。需求书只给场地尺寸或平面图、未说明进出方向的，视为缺失，必须询问。
- 存储与搬运单元及**货物尺寸**：每种搬运单元的长×宽×高与重量；单件/卷装尺寸与重量；最大与典型值；堆叠或卷装方式；多品类时逐类给出。只给托盘规格、未给货物高度、单件尺寸或单托载重的，视为缺失，必须询问。
- 当前/目标库存口径，或足以计算库存的需求
- 入库和出库的峰值口径（小时/日/年、单托/单件、同时系数）
- 可用场地净尺寸、净高、柱网及显著限制
- 主要收发货、拣选和人机接口方式

### P1：同一轮集中追问

- SKU 数量、ABC 特征、批次和效期
- 增长预留、服务水平、冗余和可用性
- 温湿度、消防、危险品、洁净等特殊条件
- 信息系统接口、标签方式、外部设备
- 预算、工期、验收场景和强制标准
- 托盘是甲方现有还是新设计、材质和货架支承方式；候选堆垛机型号与参数来源（厂家样本/技术协议）。堆垛机电机默认按成套含电机处理，只有改造、自建、分标段采购等明确不含电机时才需单独确认并选型。

### P2：可采用默认，但仍须声明

- 仅限不影响容量、吞吐、布局、设备选型和合规结论的参数：版式、报表格式、培训人数、备件比例等。
- 采用默认值前仍应在问题清单的“建议值”中列明，采用后写入 `assumptions` 和敏感性分析。
- 任何可能改变工程结论的数据都不属于 P2；即使需求书未写，也必须先问。

问题清单按 P0 优先排序，只列会改变容量、吞吐、布局、设备或合规结论的项目。每个问题给出原需求缺口、出处、影响、备选项或推荐默认值，方便甲方一次答复。

### 3.1 不确定数据的判定

出现以下任一情形即属“不确定”，必须列入问题清单，不得自行补数：

| 情形 | 典型表现 | 处理 |
|---|---|---|
| 未提及 | 需求书没有写物流流向、货物尺寸、载重、堆高等 | 属于 P0 的立即停止；其余同轮列出 |
| 含糊 | “约一千托”“较大托盘”“高峰期”“最近几年增长较快” | 追问具体数值、单位和时间口径 |
| 矛盾 | 正文与表格不一致、年吞吐与日吞吐差数量级、不同章节尺寸不同 | 列出两处原文和位置，请甲方确认以哪处为准 |
| 多值未定基准 | 给出最大/最小尺寸或不同托盘规格，但未说明设计取值 | 追问设计基准取最大、典型还是分别建库 |
| 单位或基准不明 | mm 与 m、单托与单件、净高与梁下净高、日需求与班次需求 | 追问单位、基准和统计口径 |
| 无来源推断 | 只有“按行业通常做法”“厂家一般这样” | 追问来源；无来源则作为假设候选，不直接采用 |
| 无法读取 | 扫描图、照片、模糊 PDF、无法解析的表格 | 请甲方提供文字参数或可读文件，不猜 |

用户未答复或答复仍不完整时，不进入方案设计、不生成交付书。若用户明确授权按建议值推进，须将每个取值写入 `assumptions` 和 `open_issues`，并在交付书中标注影响与敏感性。

### 3.2 问题清单格式

按以下表格或等价结构逐项列出，一轮集中发送：

| 编号 | 类型 | 问题与原文出处 | 不确认会影响什么 | 建议选项/默认值 | 请甲方确认 |
|---|---|---|---|---|---|
| Q-01 | 缺失 | 需求书只给场地 96 m × 52 m 和“西侧临路”，未说明货物从哪侧入库、哪侧出库 | 决定收货月台、输送方向、存储区排布和主物流是否交叉 | A 西进东出；B 东进西出；C 同侧进出；D 其他（请注明） | 请选择并说明出入口位置 |
| Q-02 | 缺失 | 需求书只写“1200×1000 标准托盘”，没有货物高度、单托重量、单件尺寸和是否可堆叠 | 决定货格高度、货架层数、载荷校核和提升能力 | 请提供最大/典型：长×宽×高(mm)、单托载重(kg)、单件/卷装尺寸(mm)、堆叠层数 | 请补充数值 |
| Q-03 | 矛盾 | 第 2 章写日均出库 400 托，第 5 章写年出库 8.5 万吨（折合约 280 托/天） | 峰值吞吐和设备数量结论相差 14 倍 | 请确认采用哪个口径，或提供旺季峰值与作业天数 | 请确认 |

要求：

- 一轮问完所有关键项并编号，不要只问一个再等下一轮。
- 每个问题必须写出“影响什么”，并给备选项或建议值，降低甲方答复成本。
- 交付书和模型不得把“需求书未提及”写成“甲方无要求”，只能记为待确认或假设。

## 4. 数值一致性与矛盾

- 峰值吞吐不得小于年均吞吐换算值，除非甲方明确存在季节性且模型采用峰值。
- 同一搬运单元在所有计算中使用同一尺寸和重量。
- 设计库位数必须覆盖目标库存、增长和空位要求。
- 布局总占地不得超过场地净尺寸，主要通道和作业区不能重叠。
- 设备能力必须采用同一时间单位和可用性口径。
- 流向与布局必须一致：`site.inbound_side` / `site.outbound_side` 要与模型中收货区、发货区的位置以及 `layout.flows` 的起点和方向互相印证；不一致时先确认流向，不能靠修改文字掩盖。
- 无法同时满足时，列出当前需求、计算结果和最小缺口；不要降低关键要求来制造“通过”。

