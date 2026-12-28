# 一键安装提示词

把下面整段内容复制给 AI 助手（WorkBuddy、Codex 等），即可让它自动安装本仓库中的 `automated-warehouse-delivery` skill。

```text
请帮我把一个 Skill 安装到当前环境。请实际完成安装并验证，不要只给我操作说明。

Skill 名称：automated-warehouse-delivery（自动化立库项目交付）
来源仓库：https://github.com/studierzheng/automated-warehouse-delivery-skill-G5-
仓库内目录：skills/automated-warehouse-delivery

安装步骤：
1. 判断当前环境并把 Skill 安装到全局 skills 目录：
   - WorkBuddy：~/.workbuddy/skills/automated-warehouse-delivery（项目级可放 .workbuddy/skills/automated-warehouse-delivery）
   - Codex：~/.codex/skills/automated-warehouse-delivery
2. 获取仓库（git clone 或下载 ZIP 均可），不要只下载单个 SKILL.md，references、scripts、assets、tests 必须完整保留：
   git clone https://github.com/studierzheng/automated-warehouse-delivery-skill-G5-.git
3. 将仓库中的 skills/automated-warehouse-delivery 整个目录复制到安装目录。如果目标目录已存在，先备份为 automated-warehouse-delivery.bak-<时间> 再替换。
4. 不要修改 Skill 内的任何文件内容，不要改动 scripts/references/assets/tests。
5. 安装后检查并报告：
   - 实际安装路径；
   - 安装目录内是否存在 SKILL.md、references/、scripts/、assets/、tests/；
   - 读取 SKILL.md 并确认 Skill 可被当前环境识别；
   - 列出安装的主要文件数量或目录摘要。
6. 如果 git clone 失败、GitHub 返回 404 或需要登录，请直接告诉我“仓库无法访问”，让我把仓库设为 Public 或提供 ZIP/本地路径；不要伪造安装结果，也不要把 GitHub 凭据写进命令、文件或日志。

如果我是直接给你压缩包或本地目录：请解压/读取后按第 3-5 步安装到同样的 skills 目录，不要重新下载。

环境说明（安装后提示我即可，不要自动安装重型软件）：
- 生成 Word 交付书需要 Windows + Microsoft Word。
- 托盘 DWG 出图为可选功能，需要 AutoCAD + 安装了 pywin32 的 Python。
- 文本型 PDF 需求提取为可选功能，需要 uv。
```

## 手动安装

```bash
git clone https://github.com/studierzheng/automated-warehouse-delivery-skill-G5-.git
```

然后将 `skills/automated-warehouse-delivery` 整个目录复制到：

- WorkBuddy：`~/.workbuddy/skills/automated-warehouse-delivery`
- Codex：`~/.codex/skills/automated-warehouse-delivery`
