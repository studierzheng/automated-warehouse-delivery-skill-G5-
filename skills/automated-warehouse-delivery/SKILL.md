---
name: automated-warehouse-delivery
description: Generate or review a Chinese automated high-bay warehouse project delivery document from customer requirements, including requirement audit, engineering sizing, equipment and layout design, implementation planning, traceability, and Word output validation. Use for AS/RS project deliverables; do not use for generic warehouse prose that requires no engineering analysis. Always clarify missing or uncertain inputs such as logistics flow direction (inbound/outbound sides) and cargo dimensions before designing.
metadata:
  short-description: Generate automated warehouse delivery documents
---

# 自动化立库项目交付

把甲方项目需求书转化为一份可提交、可复核的中文 Word 项目交付书。交付书必须让读者能从甲方需求追到设计假设、计算、设备、布局和验收指标，而不是只得到一份说明性文章。

## 适用边界

适用于常温或特殊环境的托盘/料箱自动化立体库概念设计、方案设计和课程项目交付。输出是乙方设计文件，不替代施工图、结构计算书、消防审查、制造商最终选型或注册工程师签章。

## 工作流

1. 确定本 `SKILL.md` 所在目录为 `skillDir`。先读取 [references/requirements-intake.md](references/requirements-intake.md)。
2. 对 `.docx`、文本型 `.pdf` 或 `.txt` 输入，运行：

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$skillDir/scripts/extract-requirements.ps1" -InputPath $sourcePath -OutputPath $textPath
   ```

   PDF 需要本机 `uv` 自动提供 `pypdf` 文本提取环境；DOCX 提取和 Word 成稿不需要 Python。扫描版 PDF 没有可提取文字时，说明限制并请用户提供文字版或关键参数。
3. 从需求文本建立 `design-model.json`，至少覆盖项目、设计依据、需求追溯、商品与包装、库存、吞吐、场地、候选方案、设备接口、布局、设备、软件、作业、人员、安全、投资、进度、风险、假设和开放问题。字段契约见需求采集参考。进入深化设计后补充 `pallet_design`、`stacker_crane_selection`、`mechanical_check_inputs` 和 `engineering_checks`，字段见对应参考文件。
4. 在写方案前执行需求门槛：

   - 先核对需求书是否明确给出**物流流向**和**货物尺寸**：
     - 物流流向：货物从哪一侧或哪个出入口入库、从哪一侧出库、场地出入口与道路方向、单向或双向、是否要求先进先出、是否跨层或跨区转运。需求书只写场地长宽、只贴平面图，或只写“西侧有路”而没有说明进出方向的，视为缺失，必须询问。
     - 货物尺寸：每一种搬运单元（托盘、料箱、卷布、长料等）的长×宽×高与重量，单件/卷装的尺寸与重量，最大与典型值，堆叠或卷装方式，多品类时逐类说明。只给托盘规格而没有货物高度、单件尺寸或单托载重的，视为缺失，必须询问。
   - 关键项缺失、相互矛盾或存在其他不确定数据时，按 [references/requirements-intake.md](references/requirements-intake.md) 第 3 节格式，只发送一次集中问题清单，逐项写出原文缺口、会影响的设计结论和供选择的建议值；本轮不生成交付书。不确定数据包括：需求书没写、写得含糊、前后矛盾、单位或时间口径不明、给出多个值但未说明取哪个、图纸/扫描页无法读取、只有“行业通常”而没有来源。
   - 不得用“行业通常”“一般项目”“大概”自行补数。只有纯版式、报表格式、培训人数、备件比例等不影响容量、吞吐、布局、设备选型和合规结论的参数，才可按参考文件默认并写入假设；任何可能改变工程结论的不确定数据都必须先问。
   - 同轮确认托盘由甲方提供还是新设计、材质与货架支承方式（未确认前先问）。堆垛机电机默认按整套供货含电机处理，不作为阻断门槛；只有旧设备改造、自行采购电机/驱动、分标段采购等明确不含电机的情况，才在 `stacker_crane_selection.motor_supply` 填“不含电机”并按第 6 步补选，计入设备清单和投资。
   - 用户回答后，把答案写回模型，来源记为“甲方答复”。只有用户明确授权“按建议值推进”时，才可采用建议值，并逐条写入 `assumptions`、开放问题和敏感性分析。
5. 通过门槛后读取 [references/engineering-design.md](references/engineering-design.md) 和 [references/equipment-interface-controls.md](references/equipment-interface-controls.md)，完成至少两个候选方案的定量比较，并建立托盘、货架、堆垛机、输送、土建和图纸接口控制表。需要论证自动化技术路线或做投资效益测算时，另读 [references/automation-options-and-business-case.md](references/automation-options-and-business-case.md)。原需求无法同时满足时，返回具体缺口，不虚构可行方案。
6. 完成托盘设计、货物进深和堆垛机选型：
   - 读取 [references/pallet-design-and-dwg.md](references/pallet-design-and-dwg.md)，填写 `pallet_design`，计算货物进深、货格净进深和货叉长度。
   - 读取 [references/stacker-crane-motor-selection.md](references/stacker-crane-motor-selection.md)，运行：

     ```powershell
     powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$skillDir/scripts/select-stacker-crane.ps1" -ModelPath $modelPath -Apply
     ```

     脚本按载荷、提升高度和综合设计率筛选候选并写入 `stacker_crane_selection.candidates`。必须把至少两个可行候选（只有一个时说明排除原因）连同关键参数、**优点、缺点**和参考周期呈现给用户，**等用户选定型号或配置后**再写回 `selected_id`、`selected_model` 和 `selection_status = "已选择"`；不得替用户直接拍板。候选参数必须来自厂家样本或技术协议，示例目录的参数只能作示例，不能写成承诺；需要真实型号时先检索或向甲方索取厂家公开样本，填入目录并保留来源，不得编造型号或参数。
   - 电机供货范围为“不含电机”时，按同一参考文件的公式选择各机构电机功率并写入 `motor_inputs`，把电机、驱动器和制动器计入设备清单与投资；为“含电机”时只写供货边界和接口验收要求。
7. 运行工程校核（进深/货叉行程、效率与 N-1、电机、力学）：

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$skillDir/scripts/check-engineering.ps1" -ModelPath $modelPath -Apply
   ```

   读取 [references/mechanical-checks.md](references/mechanical-checks.md) 准备截面参数；任何“不通过”项先修正截面、跨度、载重或电机选择，再进入校验和成稿。简化力学结论必须标注“方案级校核，施工图由结构专业复核并取得厂家计算书”。
8. 运行一致性校验：

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$skillDir/scripts/validate-design.ps1" -ModelPath $modelPath
   ```

   有错误时修正模型后重新校验；警告应转化为假设、风险或待确认事项。
9. 生成 Word：

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$skillDir/scripts/build-delivery.ps1" -ModelPath $modelPath -OutputPath $docxPath
   ```

   不指定输出路径时，脚本在当前目录生成 `自动化立库项目交付书_项目名_v1.0.docx`。
10. 用户需要托盘设计图时，使用安装了 `pywin32` 的 Python 与本机 AutoCAD 运行：

    ```powershell
    python "$skillDir/scripts/draw-pallet-dwg.py" --model $modelPath --output "托盘设计图_项目名.dwg"
    ```

    DWG 为附加交付物，失败时报告是缺 AutoCAD、缺 pywin32 还是参数不完整，不得伪造 DWG。完成后检查脚本返回的实体数、图层与校验结论，并同时报告 `.params.json` 参数快照路径。
11. 重新以只读方式打开生成的 Word，检查页数、目录、表图、布局图和异常提示。确认脚本报告的结构检查全部通过后，再向用户报告文件路径、所用关键假设、仍然开放的事项和验证结果。

## 强制质量规则

- 中文、公制、单一 `.docx`。只有用户明确要求时，才附加其他文件。
- 不以“行业通常”替代关键数值。物流流向、货物尺寸、场地、目标库存、峰值作业量和主要出入库条件是关键输入；需求书未写清或存在不确定数据时先集中询问，不默认、不猜测。
- 未获确认的关键输入（尤其是入库/出库方位、货物尺寸与重量）不得进入方案计算；用户授权采用建议值时必须在模型和交付书中标注为假设。
- 每个主要设备数量必须有需求、能力、数量、余量和计算公式；正文不得出现无来源的设备数量。
- 容量、空间和吞吐必须通过校验脚本。计算不能通过时不能靠改文字掩盖冲突。
- 托盘、货架、堆垛机和输送机必须进行交接净空及载荷校核，包括货物进深、货叉长度、货格进深和叉孔高度。设备速度不得直接冒充当整机周期。
- 堆垛机型号/配置必须给出可比较的候选及优缺点，由用户选择后才能冻结；候选参数必须有来源，示例配置不得冒充实测型号或报价。
- 堆垛机电机默认按成套供货含电机处理，不作为校核阻断项；明确不含电机时必须补做 RMS 工作制电机选型并计入设备清单与投资；含电机时写明供货边界。
- 货架几何、货位数、巷道与堆垛机数量必须闭合：`positions = rows × levels × bays × pallets_per_bay`，货架长度/深度放进存储区，一机一巷，N-1 能力满足或在模型中声明可接受降级。
- 托盘设计、货物进深/货叉行程、堆垛机效率与 N-1、货架/堆垛机力学简化校核必须进入模型和计算书；力学荷载和跨度要从层数、载重和货位节距推导，不能手填自洽值，结果不得声称已通过结构审查。
- DWG 图纸只在用户需要且 AutoCAD 与 pywin32 可用时生成；无法生成时说明原因并提供参数表，不得伪造图纸文件。
- 需求表中的每条甲方约束都要有设计响应和验收方式。无法响应的内容列入偏差表。
- 标准编号、消防、结构、企业推荐值和设备参数必须写明适用版本或“待专项校核”，不声称已通过法定审查。项目合同、现行标准和制造商书面资料优先于案例经验值。
- 不保留未完成占位符、空章节、失效目录、无编号图表或无依据的绝对化承诺。

