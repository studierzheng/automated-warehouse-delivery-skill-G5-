# 托盘设计与 DWG 出图

本文件在完成货物尺寸与货架接口后读取。托盘是立库的搬运单元和承载基础，必须先于货位、货架和堆垛机接口冻结；托盘未定型时，货格尺寸、货叉开口和载荷校核都属于待确认。

## 1. 设计要求

- **尺寸匹配**：外廓长×宽与原需求/托盘规格一致；明确 `rack_depth_mm`（沿货架进深方向）与 `along_beam_mm`（沿横梁方向），并与 `goods.pallet` 及 `design_interface.pallet_interface.fork_direction` 保持一致。
- **承载**：动载（搬运）≥ 单托货物重量；静载（堆叠/存放）≥ 实际可能堆载；货架载荷（搁在横梁上）≥ 单托货物重量。三者不能只写一个。
- **货架支承**：明确双纵梁/三纵梁/田字底或垫块支承方式，确保托盘纵梁落在货架横梁上；不能只用“田字底”却按四点支承计算。
- **进叉**：`entry_height_mm` 必须不大于 `pallet_interface.fork_opening_height_mm`；`fork_opening_width_mm` 与货叉宽度/外宽匹配；明确进叉方向。
- **材料**：木质（松木/硬木，需说明含水率、防虫/熏蒸和防火处理）、塑料（HDPE/PP，易清洗、卫生）、钢制（重载、耐久）按货物、环境和成本选择。
- **结构**：顶铺板数量与厚度、纵梁/垫块布置、底板厚度；给出托盘自重（影响电机和提升载荷）。
- **使用**：可堆叠层数、标签安装位置、维修/报废判据；食品、医药、冷链、危化等场景补充卫生、温湿度和防静电要求。
- **挠度**：给出托盘/货架梁挠度限值或按 `mechanical_check_inputs` 校核。

## 2. 模型字段

```json
"pallet_design": {
  "type": "川字型木托盘",
  "material": "松木",
  "length_mm": 1200,
  "width_mm": 1000,
  "height_mm": 150,
  "rack_depth_mm": 1000,
  "along_beam_mm": 1200,
  "weight_kg": 35,
  "dynamic_load_kg": 1000,
  "static_load_kg": 2000,
  "rack_load_kg": 800,
  "entry_height_mm": 115,
  "fork_opening_width_mm": 260,
  "bottom_board_thickness_mm": 15,
  "support_type": "货架双纵梁支承",
  "deck": "顶铺板 5 块、纵梁 3 根、垫块 9 块",
  "stacking": "空托盘可堆叠 8 层",
  "deflection_limit_mm": 5,
  "notes": ["托盘外廓 1200×1000×150 mm，动载 1000 kg，货架载荷 800 kg。"]
}
```

说明：

- 顶铺板厚度未写时，脚本按 `height_mm − entry_height_mm − bottom_board_thickness_mm` 计算并校验闭合。
- 纵梁根数/宽度未写时，脚本按三根等宽纵梁、两个宽度为 `fork_opening_width_mm` 的叉孔自动推导；推导失败（叉孔过宽）应报错而不是硬画。
- `pallet_design` 与 `goods.pallet` 尺寸、重量不一致时先查清上游数据，不能两套口径并存。

## 3. 托盘 DWG 出图

本功能的画图流程参考并改编自 `autocad-dwg-redraw`（`pengxiaoan/autocad-dwg-redraw-skill`）的“参数驱动 + 图层规范 + 可回归校验”做法，但不做源 DWG/PDF 重绘，而是按模型的 `pallet_design` 新建托盘方案图。

### 3.1 前置条件

- Windows + 已授权安装的 AutoCAD（脚本通过 COM 启动/连接 AutoCAD 并保存 DWG）。
- Python 3，且该解释器能 `import win32com.client`、`import pythoncom`（即安装了 pywin32）。不同机器可能有多个 Python，先用 `python -c "import win32com"` 验证；若默认 `python` 不带 pywin32，使用带该库的解释器运行脚本。
- 没有 AutoCAD 或 pywin32 时，明确说明无法出 DWG，交付书仍可输出托盘参数表；不得伪造 `.dwg` 或把 DXF 改后缀冒充 DWG。

### 3.2 命令

```powershell
python "$skillDir\scripts\draw-pallet-dwg.py" --model "$modelPath" --output "托盘设计图_项目名.dwg"
```

可选参数：

- `--force`：覆盖已存在的输出文件；默认不覆盖，而是自动加时间戳另存，避免破坏已有图纸。
- `--output` 路径的父目录不存在时会自动创建。

运行成功会打印实体数、图层统计、校验结论并生成同名 `.params.json` 参数快照（可据此重画）。

### 3.3 画什么

脚本在模型空间 1:1（单位 mm）绘制：

- 俯视图：托盘外轮廓、三根纵梁虚线位置、中心线、进叉方向文字。
- 端视图（进叉面）：外轮廓、顶板/底板、三根纵梁形成的两个叉孔，标注总宽、总高、进叉高度、叉孔宽度。
- 侧视图（长边）：外轮廓、顶板/底板和纵梁位置，标注长度。
- 标题栏：项目名、托盘类型/材料、外廓尺寸、进叉参数、动/静/货架载荷、图号、单位、比例、日期。
- 图层：`OUTLINE`、`HIDDEN`、`DIM`、`TEXT`、`TITLE`、`CENTER`。

### 3.4 校验与边界

脚本关闭图纸前校验：文件已保存且非空、实体数 ≥ 20、`OUTLINE`/`DIM`/`TEXT`/`TITLE` 图层均有内容、尺寸标注 ≥ 4 个、文字对象 ≥ 3 个；不满足返回非 0 退出码并打印 `CHECK WARNINGS`。

边界：

- 输出为**方案图**，不替代托盘厂家加工图；不含钉接/焊接节点、倒角、木材缺陷、承载试验和 BOM。
- 图纸参数以 `design-model.json` 的 `pallet_design` 为唯一来源，不要在 AutoCAD 里手改后当来源；需要修改时改模型后重画。
- 中文文字使用 `SimSun` 文字样式；若目标机器无该字体，AutoCAD 可能替换字体，需在交付时说明。
- 不在无明确尺寸的情况下按比例猜画；`pallet_design` 缺失或尺寸不闭合时脚本报错退出。
- DWG 为 2018 格式（AC1032），可在 AutoCAD 2018 及以上打开；其他版本另存时请自行确认兼容性。

## 4. 流程顺序

1. 需求门槛确认货物尺寸/重量与搬运单元（见 `requirements-intake.md`）。
2. 填写 `pallet_design`，运行 `validate-design.ps1` 与 `check-engineering.ps1 -Apply`（检查进深、叉孔、承载与力学）。
3. 运行 `build-delivery.ps1`，交付书第 4.1 节输出托盘设计参数表。
4. 需要图纸时运行 `draw-pallet-dwg.py`，把 `.dwg` 作为附加交付物；如果用户要求随 Word 一起给，说明主交付物仍是 Word，DWG 为单独文件。
