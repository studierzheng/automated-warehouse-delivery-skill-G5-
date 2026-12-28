# 自动化立库项目交付 Skill

本仓库包含 `automated-warehouse-delivery` skill 的源文件、Word 模板、领域规范和测试样例。skill 根据甲方的自动化立库需求书完成需求门槛检查、库容与吞吐计算、托盘与货物进深计算、堆垛机型号比选与电机选型、货架/堆垛机力学简化校核、设备与布局设计，并生成单份中文 `.docx` 项目交付书；需要时可按托盘设计参数生成 DWG 图纸。

## 调用与安装

skill 源码位于 `skills/automated-warehouse-delivery/`，按使用环境复制到对应 skills 目录即可：

- **Codex**：复制到 `~/.codex/skills/`；`agents/openai.yaml` 是 Codex 界面元数据。
- **WorkBuddy**：复制到 `~/.workbuddy/skills/`（用户级）或项目目录下的 `.workbuddy/skills/`（项目级）。WorkBuddy 只读取 `SKILL.md` 与同目录的 references/scripts/assets/tests，不需要 `agents/openai.yaml`。

**一键安装**：把 [INSTALL.md](INSTALL.md) 里的提示词整段复制给 AI 助手，即可让它自动下载并安装本 skill。

调用示例：

```text
使用 $automated-warehouse-delivery，根据附件需求书生成项目交付书。
```

需求书缺少场地、库存、峰值作业量、货物单元、物流流向或货物尺寸等关键信息时，skill 会先集中追问，不生成半成品。

## 运行要求

- Windows + Microsoft Word（需求书提取、交付书成稿与布局图渲染均通过 Word COM 和 .NET `System.Drawing` 完成）。
- 仅读取文本型 PDF 需求书时需要 `uv`（自动提供 `pypdf` 环境）。
- 托盘 DWG 出图为可选功能：需要本机 AutoCAD（通过 COM 保存 DWG）以及安装了 `pywin32` 的 Python 3。没有 AutoCAD 时仍可生成 Word 交付书和托盘参数表，但会明确报告无法输出 DWG。
- 运行前可先检查 `python -c "import win32com.client"`，若失败说明该解释器没装 pywin32，请换用带 pywin32 的 Python（例如 `py -3.14` 或自行安装）。

## 目录结构

```text
skills/automated-warehouse-delivery/
├── SKILL.md                  工作流与质量规则
├── references/               字段契约、设计公式、接口控制、文档要求、技术路线与效益、堆垛机/电机/力学/托盘
├── scripts/                  需求提取、设计校验、工程校核、选型、交付书生成、托盘 DWG、模板生成
├── assets/                   Word 交付书模板、堆垛机候选配置示例库
└── tests/                    需求样例、设计模型样例与回归测试
```

## 测试

模型校验与约束测试：

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\skills\automated-warehouse-delivery\tests\run-tests.ps1
```

包含 Word 生成测试：

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\skills\automated-warehouse-delivery\tests\run-tests.ps1 -IncludeDocument
```

包含托盘 DWG 出图测试（需要 AutoCAD 与带 pywin32 的 Python，生成文件写入测试临时目录）：

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\skills\automated-warehouse-delivery\tests\run-tests.ps1 -IncludePalletDwg
```

文件提取测试覆盖 Word 和文本型 PDF。PDF 提取使用 `uv` 提供的 `pypdf` 环境；Word 成稿、容量计算、工程精度校核和设计校验不依赖 Python；仅 DWG 出图需要 AutoCAD + pywin32。
