# Native Word Publisher（原生 Word 出版与精修 Skill）

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

[English Documentation](./README.md)

**Native Word Publisher** 是一个开源、跨平台的 [Agent Skill](./SKILL.md) 与命令行工具链（`nwp`），用于在本地生成并像人类排版师一样精细打磨**原生可编辑 Microsoft Word（`.docx`）**与 **PDF** 文档。

### 三大核心能力
1. **人类手工级精细操控（告别写死模板）**
   - **声明式组合样式（`--style-override` / `--set`）**：原生支持中文字号（`三号`/`小四`/`五号` 等）、`cm`/`pt` 边距、固定值行距（`exact:22pt` / `固定值20磅`）与倍数行距、H1–H4 独立规则、奇偶页/首页不同页眉页脚、三线表/全框线/极简横线自由切换。
   - **正文局部排版指令**：支持显式分页 `::: {.pagebreak}`、横向宽页分节 `::: {.landscape}`、右对齐落款 `::: {.signature}`、防跨页块 `::: {.keep-together}`、单表风格与列宽比例 `::: {.table style="grid" widths="20,50,30"}`，以及行内着重 `[关键文字]{color="#B91C1C" bold="true"}`。
   - **外科微调闭环（`nwp inspect` + `nwp patch`）**：先导出文档结构索引，再按视觉检查结果精准调整分页、单表列宽/底色、单图厘米或百分比宽度、指定段落样式与文本。
2. **上传模板自动识别与精准依模板排版**
   - **`nwp analyze` 四类自动判别**：自动识别 Word 样式/封面模板（`.docx`/`.dotx`）、无占位符空白官方表格、已有 `docxtpl` Jinja2 模板，以及 PDF 成品参考样式。
   - **真正保留模板 DNA（`--from-template`）**：突破原生 `pandoc --reference-doc` 丢封面、丢校徽页眉、中文自定义样式（如 `论文正文`/`一级标题`）失效的痛点，支持 `template-strict` / `template-enhanced` 双模式、`--keep-frontmatter` 保留原封面声明并替换字段，以及 `--strip-md-heading-nums` 防止自动编号重复。
   - **空白官方表单免改造填报（`nwp fill-form`）**：自动识别合并单元格、标签配对格、多段意见框与勾选框（`☐` → `☑`），用户无需手工插 `{{ var }}` 即可原样保留格式填报。
3. **出版级原生 OOXML 与零弹窗严格门禁**
   - 原生可编辑 OMML 数学公式（按所处容器自动同步字号）、Typst / matplotlib 双轨矢量图嵌入（`asvg:svgBlip` + 300 DPI PNG）、严格遵循 ECMA-376 子节点顺序与 OPC `[Content_Types].xml` 全包自愈（`nwp sanitize`），实现 macOS Microsoft Word 真正零弹窗域/目录刷新与 TrueType 子集嵌字（Linux/Windows 自动回退 LibreOffice），配合升级后的 `nwp verify` 一键包完整性与 schema 门禁。

---

## 效果实拍对比

### 1. 6 套内置实用预设（跨平台 Word 原生字体，零走样）
全部 6 套预设均基于 Windows 与 macOS 版 Microsoft Word 原生内置字体构建，并针对各自场景配套信息卡、代码块、警告提示、红头版头与表格规范。若需投稿特定期刊或遵循特定高校格式，既支持直接上传官方模板，也支持由 Agent 从官网检索官方 Word 模板或格式指南后精准复刻。

![6 套内置实用预设 Microsoft Word 实机渲染总览](./docs/showcase/04_six_practical_presets.png)

| 预设名 | 适用场景 | 核心排版与专属结构 |
|---|---|---|
| `business` *(默认)* | 商务方案、商业报告、项目标书 | 微软雅黑 + Aptos 五号（10.5pt），藏青页眉条，2/4 列 `::: {.meta}` 信息卡，深蓝白字 `business_clean` 商务表格，琥珀色 `.warning` 提示框 |
| `briefing` | 周报月报、会议纪要、一页纸简报 | 2.0×2.2cm 紧凑边距，1.25× 行距无缩进，蓝号双色 H2，紧凑信息栏与待办/KPI 浅蓝表头 |
| `gov_official` | 中文标准公文（GB/T 9704） | 上 3.7/下 3.5/左 2.8/右 2.6cm 边距，华文中宋二号居中标题，仿宋三号固定值 28 磅正文，可选红头与发文字号（`--kicker`/`--subtitle`），`— 1 —` 页码 |
| `thesis` | 高校学位论文、开题报告、课程论文 | 2.54×3.0cm 边距，宋体小四 + Times New Roman 固定值 22 磅，黑体三号/四号/小四标题，Cambria Math 公式，纯黑三线表 |
| `tech_spec` | 架构设计 RFC、PRD、接口规格书 | 2.2cm 宽版心无缩进，原生灰底左竖线 `SourceCode` 代码块、行内代码胶囊、`.warning` 警示框与参数表格 |
| `journal_general` | 通用学术期刊、预印本、组会汇报 | 黑白极简书刊风（宋体 + Times New Roman 五号、楷体 LaTeX 双细线摘要、`threeparttable` 三线表底注、`— X / Y —` 页码） |

*（旧版 CLI 主题名 `journal_pro` / `journal` / `oxbridge` / `academic` / `editorial` / `modern` 均保留兼容别名，已有脚本无需修改。）*

### 2. Markdown → 出版级原生 Word（OMML 公式 + 三线表 + Typst 双轨矢量图）
![Markdown 转出版级原生 Word 对比](./docs/showcase/01_academic_publishing.png)

### 3. 空白官方审批表免改造填报（`nwp fill-form`，无需 `{{ var }}`）
![空白 Word 审批表填充前后对比](./docs/showcase/02_blank_form_filling.png)

### 4. PDF 样张风格反演复刻（`nwp analyze --emit-override` → `nwp build`）
![PDF 样张逆向复刻为原生 Word 对比](./docs/showcase/03_pdf_reference_reproduction.png)

---

## 平台支持矩阵

| 级别 | 平台 | 完整能力 |
|---|---|---|
| **Tier 1（全保真）** | **macOS + Microsoft Word** | 全部核心能力 + 零弹窗 MS Word 域/目录刷新、TrueType 子集嵌字（`--embed-fonts`）与原生 Word PDF 导出 |
| **Tier 2（跨平台）** | **macOS / Linux / Windows** | 完整 `.docx` 编译、模板提取与复刻、空白表填报、`docxtpl`、`inspect`/`patch`、双轨 SVG 嵌入、`verify`，以及无头 LibreOffice PDF 导出 + `pdftoppm` 逐页视觉审校 |

---

## 快速安装

### 1. 安装到 Agent Skills 目录
采用标准 `SKILL.md` 目录结构，兼容 Antigravity、Claude Code、Codex、Cursor 等主流 Agent 工具：

```bash
# Antigravity
git clone https://github.com/jinmuheyang/native-word-publisher.git \
  ~/.gemini/config/skills/native-word-publisher

# Claude Code
git clone https://github.com/jinmuheyang/native-word-publisher.git \
  ~/.claude/skills/native-word-publisher

# OpenAI Codex
git clone https://github.com/jinmuheyang/native-word-publisher.git \
  ~/.codex/skills/native-word-publisher
```

Windows 下可分别克隆至 `%USERPROFILE%\.gemini\config\skills\native-word-publisher`、`%USERPROFILE%\.claude\skills\native-word-publisher` 或 `%USERPROFILE%\.codex\skills\native-word-publisher`。

### 2. 基础依赖与一键初始化

- **推荐安装（完整能力，一步到位）**：安装 **Quarto**（内置 Pandoc + Typst，**无需单独再装 Pandoc**，同时解锁 `.qmd` 与 `nwp fig-typst` 双轨矢量图）+ **Poppler**（用于逐页看图审校与 PDF 样张逆向分析）。
- **轻量安装 / Linux 极速起步**：安装独立 **Pandoc** + **Poppler**（完整支持 `.md` 编译、模板复刻与填表，不含 `.qmd` 和 Typst 绘图）。未安装 Microsoft Word 时补装 **LibreOffice** 用于 PDF 导出。

```bash
# macOS (Homebrew) — 推荐完整安装（Quarto 自带 Pandoc + Typst）
brew install --cask quarto && brew install poppler
# 轻量替代方案（仅编译 .md / 模板 / 填表，不含 Typst 矢量图）：
# brew install pandoc poppler
# 可选（仅在未安装 Microsoft Word 时需要）：
# brew install --cask libreoffice

# Ubuntu / Debian（轻量 apt 一键安装；如需 Quarto + Typst，请从 quarto.org 安装 .deb 包）
sudo apt-get install -y pandoc poppler-utils libreoffice librsvg2-bin

# Windows（WinGet — Quarto 自带 Pandoc + Typst；仅生成 .docx 时 LibreOffice 可选）
winget install --id Posit.Quarto -e
winget install --id oschwartz10612.Poppler -e
winget install --id TheDocumentFoundation.LibreOffice -e
```

一键初始化独立虚拟环境并自检：

```bash
# macOS / Linux / Windows Git Bash
./scripts/nwp setup
./scripts/nwp doctor

# Windows CMD（PowerShell 请在前面加 `&`，例如 `& .\scripts\nwp.cmd doctor`）
scripts\nwp.cmd setup
scripts\nwp.cmd doctor
```

> `nwp_paths.py` 会自动扫描 `PATH` 及常见 Windows 默认安装目录（`Program Files`、`Program Files (x86)`、`LOCALAPPDATA` 及 WinGet/Scoop/Chocolatey shims）来发现 Quarto、Poppler 与 LibreOffice。

---

## 常用场景示例

### 1. 开箱即用的 6 套实用预设 + 提示词微调
内置 6 套跨平台 Word 原生字体预设：`business`（商务方案，默认）、`briefing`（工作汇报/会议纪要）、`gov_official`（中文标准公文 GB/T 9704，支持可选红头）、`thesis`（高校学位论文/开题报告）、`tech_spec`（技术文档/PRD）、`journal_general`（通用学术期刊；若指定目标期刊，支持从官网检索或由用户上传官方模板）。

```bash
# 商务方案 / 商业报告
./scripts/nwp build proposal.md --theme business --kicker "Q4 项目方案" --out proposal.docx

# 中文标准公文（带可选红头与发文字号）
./scripts/nwp build notice.md --theme gov_official \
  --kicker "XX单位文件" --subtitle "X字〔2026〕12号" --out notice.docx

# 高校论文 + 按需细节微调
./scripts/nwp build report.md --theme thesis \
  --set body.line_spacing=exact:22pt --set page.margin_left=3.0cm \
  --out report.docx

./scripts/nwp export report.docx --pdf report.pdf --embed-fonts
# Windows 下预览目录请使用 %TEMP%\nwp_preview 替代 /tmp/nwp_preview
./scripts/nwp verify report.docx --pdf report.pdf --preview-dir /tmp/nwp_preview --expect-fonts
```

### 2. 识别高校/机构 `.docx` / `.dotx` 模板并依模板排版
```bash
./scripts/nwp analyze thesis_template.dotx

./scripts/nwp build thesis.md \
  --from-template thesis_template.dotx \
  --keep-frontmatter --frontmatter-map cover_fields.json \
  --strip-md-heading-nums \
  --out thesis_final.docx
```

### 3. 填报空白官方 Word 审批表（无需手动写 `{{}}`）
```bash
./scripts/nwp analyze approval_form.docx
./scripts/nwp fill-form approval_form.docx --data form_data.json --out approval_filled.docx
```

### 4. 根据视觉检查结果做外科微调
*（Windows CMD/PowerShell 下建议使用 `--ops ops.json` 文件方式替代行内 `--op '<json>'`，避免引号转义问题。）*
```bash
./scripts/nwp inspect thesis_final.docx --audit
./scripts/nwp patch thesis_final.docx --dry-run \
  --op '{"op":"insert_page_break","target":{"heading":"二、"},"position":"before"}' \
  --op '{"op":"resize_image","target":{"image":0},"width":"80%"}'
./scripts/nwp patch thesis_final.docx \
  --op '{"op":"insert_page_break","target":{"heading":"二、"},"position":"before"}' \
  --op '{"op":"resize_image","target":{"image":0},"width":"80%"}' \
  --out thesis_final.docx
```

---

## 运行自动化测试

```bash
# macOS / Linux / Windows Git Bash
.venv/bin/python -m unittest discover -s tests -v

# Windows（CMD / PowerShell）
.venv\Scripts\python.exe -m unittest discover -s tests -v
```

## 开源协议

[MIT](./LICENSE)
