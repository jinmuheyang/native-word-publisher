# Native Word Publisher

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

[中文文档](./README.zh-CN.md)

**Native Word Publisher** is an open-source, cross-platform [Agent Skill](./SKILL.md) and CLI toolkit (`nwp`) for producing and refining publication-grade **native Microsoft Word (`.docx`)** and **PDF** documents locally — without relying on rigid fixed templates.

Unlike simple Markdown-to-DOCX converters, it combines three pillars:
1. **Prompt-Driven Human-Craft Control**: Override any typographic detail in human units (Chinese font sizes like `小四`/`三号`, `cm`/`pt`, exact fixed leading `exact:22pt`, H1–H4 rules, grid/booktabs tables), embed inline layout directives (`pagebreak`, `landscape` wide sections, `signature`, per-table `widths`, colored inline spans), and run surgical `inspect` → `patch` loops on existing `.docx` files.
2. **Intelligent User-Template Reproduction**: Feed any uploaded `.docx`, `.dotx`, or `.pdf` to `nwp analyze` — it auto-classifies institutional style/shell templates, blank official forms (with zero Jinja2 tagging required), pre-tagged `docxtpl` templates, or PDF references, preserving authentic styles, localized style IDs, logos, headers/footers, numbering, and cover shells.
3. **Publication-Grade Native OOXML & Strict Zero-Popup Verification**: Editable OMML math scaled to container context, dual-track `asvg:svgBlip` vector SVG + 300 DPI PNG figures (Typst & matplotlib), strict ECMA-376 OOXML ordering & OPC `[Content_Types].xml` self-healing (`nwp sanitize`) for true zero-popup Microsoft Word PDF export & TrueType font embedding on macOS (with LibreOffice fallback elsewhere), and an expanded `nwp verify` integrity gate.

---

## Visual Showcase

### 1. 6 Built-in Practical Presets (Cross-Platform Native Word Fonts)
All 6 presets use fonts pre-bundled in both Windows and macOS Microsoft Word so deliverables open identically without layout shift. When targeting a specific journal, conference, or university, the agent also supports uploading your local template or fetching the publisher's official Word template / Author Guidelines PDF directly.

![6 built-in practical presets rendered in Microsoft Word](./docs/showcase/04_six_practical_presets.png)

| Preset | Best Fit | Highlights |
|---|---|---|
| `business` *(default)* | Client proposals, business reports, bids | `Microsoft YaHei` + `Aptos` (10.5pt), navy header bar, 2/4-col `::: {.meta}` info cards, navy-header `business_clean` tables, amber `.warning` callouts |
| `briefing` | Weekly updates, meeting minutes, 1-page memos | Compact 2.0×2.2cm margins, 1.25× spacing, two-tone blue-numbered H2 sections, compact metadata strip, action-item tables |
| `gov_official` | Chinese official documents (GB/T 9704) | 3.7/3.5/2.8/2.6cm margins, `STZhongsong` 二号 title, `FangSong` 三号 `exact:28pt` body, optional red letterhead (`--kicker` / `--subtitle`), `— 1 —` footer |
| `thesis` | University theses, proposals (开题报告), course papers | 2.54×3.0cm margins, `SimSun` 小四 + `Times New Roman` (`exact:22pt`), `SimHei` headings, `Cambria Math`, black three-line tables |
| `tech_spec` | Architecture RFCs, PRDs, API/parameter specs | Wide 2.2cm margins, no indent, shaded `SourceCode` code boxes, inline code pills, `.warning` callouts, tinted parameter tables |
| `journal_general` | General journal manuscripts, preprints, working papers | Monochrome ink, `SimSun` + `Times New Roman` (10.5pt), LaTeX hairline abstract, `Cambria Math`, `threeparttable` footnotes |

*(Legacy CLI theme names `journal_pro`, `journal`, `oxbridge`, `academic`, `editorial`, and `modern` remain accepted as backward-compatible aliases.)*

### 2. Markdown → Publication-Grade Native Word (OMML + Three-Line Table + Typst Dual-Track SVG)
![Markdown to publication-grade native Word comparison](./docs/showcase/01_academic_publishing.png)

### 3. Zero-Tag Blank Institutional Form Filling (`nwp fill-form`)
![Blank institutional Word form before and after nwp fill-form](./docs/showcase/02_blank_form_filling.png)

### 4. PDF Style Reference Reverse-Engineering (`nwp analyze --emit-override` → `nwp build`)
![PDF style reference reverse-engineering into native Word](./docs/showcase/03_pdf_reference_reproduction.png)

---

## Platform Support

| Tier | Platform | Capabilities |
|---|---|---|
| **Tier 1 (Full Fidelity)** | **macOS + Microsoft Word** | All core features + zero-popup MS Word field/TOC refresh, subsetted TrueType font embedding (`--embed-fonts`), and MS Word-rendered PDF |
| **Tier 2 (Cross-Platform)** | **macOS / Linux / Windows** | Full `.docx` compilation, template extraction & reproduction, blank form filling, `docxtpl`, `inspect`/`patch`, dual-track SVG embedding, `verify`, and headless LibreOffice PDF export + `pdftoppm` visual inspection |

---

## Quick Installation

### 1. Install as an Agent Skill
Clone into your agent's global or project skills directory (standard `SKILL.md` layout compatible with Antigravity, Claude Code, Codex, Cursor, etc.):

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

On Windows, clone into `%USERPROFILE%\.gemini\config\skills\native-word-publisher`, `%USERPROFILE%\.claude\skills\native-word-publisher`, or `%USERPROFILE%\.codex\skills\native-word-publisher` respectively.

### 2. Prerequisites & One-Command Bootstrap

- **Recommended (Full Capability)**: install **Quarto** (bundles both Pandoc and Typst — no separate Pandoc install needed, and unlocks `.qmd` + `nwp fig-typst` dual-track vector diagrams) + **Poppler** (`pdftoppm`, `pdfinfo`, `pdffonts`, `pdftotext` for visual page audit and PDF template analysis).
- **Lightweight / Fast Linux Alternative**: install standalone **Pandoc** + **Poppler** (full `.md` → `.docx`, template reproduction, and form filling; omits `.qmd` and `nwp fig-typst`). Add **LibreOffice** when Microsoft Word is not installed.

```bash
# macOS (Homebrew) — Recommended full stack (Quarto bundles Pandoc + Typst)
brew install --cask quarto && brew install poppler
# Lightweight alternative (Markdown/templates/forms only, no Typst diagrams):
# brew install pandoc poppler
# Optional (only needed when Microsoft Word is not installed):
# brew install --cask libreoffice

# Ubuntu / Debian (Lightweight apt install; for Quarto + Typst, install the .deb from quarto.org)
sudo apt-get install -y pandoc poppler-utils libreoffice librsvg2-bin

# Windows (WinGet — Quarto bundles Pandoc + Typst; LibreOffice is optional if only generating .docx)
winget install --id Posit.Quarto -e
winget install --id oschwartz10612.Poppler -e
winget install --id TheDocumentFoundation.LibreOffice -e
```

Then bootstrap the skill's isolated Python 3.12+ virtual environment:

```bash
# macOS / Linux / Windows Git Bash
./scripts/nwp setup
./scripts/nwp doctor

# Windows Command Prompt (PowerShell: prefix with `&`, e.g. `& .\scripts\nwp.cmd doctor`)
scripts\nwp.cmd setup
scripts\nwp.cmd doctor
```

> `nwp_paths.py` checks both `PATH` and standard Windows install locations (`Program Files`, `Program Files (x86)`, `LOCALAPPDATA`, WinGet/Scoop/Chocolatey shims) for Quarto, Poppler, and LibreOffice.

---

## Key Workflows

### 1. Markdown / Quarto with Practical Presets & Prompt-Driven Styling
Built-in cross-platform presets: `business` *(default)*, `briefing`, `gov_official` (GB/T 9704), `thesis`, `tech_spec`, and `journal_general` (plus official journal/university template lookup or upload when a target venue is named).

```bash
# Use any practical preset or override any detail with human units
./scripts/nwp build proposal.md --theme business --kicker "Q4 PROPOSAL" --out proposal.docx

./scripts/nwp build notice.md --theme gov_official \
  --kicker "XX单位文件" --subtitle "X字〔2026〕12号" --out notice.docx

./scripts/nwp build paper.md --theme thesis \
  --set body.line_spacing=exact:22pt --set page.margin_left=3.0cm \
  --out paper.docx

./scripts/nwp export paper.docx --pdf paper.pdf --embed-fonts
# Windows preview dir: use %TEMP%\nwp_preview instead of /tmp/nwp_preview
./scripts/nwp verify paper.docx --pdf paper.pdf --preview-dir /tmp/nwp_preview --expect-fonts
```

### 2. Reproduce Any User-Uploaded Template (`.docx` / `.dotx` / `.pdf`)
```bash
# Auto-classify template & inspect extracted Style DNA or blank form slots
./scripts/nwp analyze university_thesis.dotx

# Compile Markdown directly into the template (preserving cover shell & localized styles)
./scripts/nwp build thesis.md \
  --from-template university_thesis.dotx \
  --keep-frontmatter --frontmatter-map cover_replacements.json \
  --strip-md-heading-nums \
  --out thesis_final.docx
```

### 3. Fill Blank Official Word Forms (No Manual `{{ var }}` Tagging)
```bash
./scripts/nwp analyze approval_form.docx
./scripts/nwp fill-form approval_form.docx --data form_values.json --out approval_filled.docx
```

### 4. Eyes-on-Page Surgical Refinement (`inspect` + `patch`)
*(On Windows CMD/PowerShell, prefer `--ops ops.json` over inline `--op '<json>'` to avoid quoting issues.)*
```bash
./scripts/nwp inspect thesis_final.docx --audit
./scripts/nwp patch thesis_final.docx --dry-run \
  --op '{"op":"insert_page_break","target":{"heading":"Chapter 2"},"position":"before"}' \
  --op '{"op":"resize_image","target":{"image":0},"width":"80%"}'
./scripts/nwp patch thesis_final.docx \
  --op '{"op":"insert_page_break","target":{"heading":"Chapter 2"},"position":"before"}' \
  --op '{"op":"resize_image","target":{"image":0},"width":"80%"}' \
  --out thesis_final.docx
```

### 5. Harmonized Dual-Track Vector Figures (SVG + 300 DPI PNG)
```bash
./scripts/nwp fig-typst architecture.typ figures/arch
./scripts/nwp python plot_metrics.py   # import apply_journal_style, save_dual_track from nwp_plot
```

---

## Testing

```bash
# macOS / Linux / Windows Git Bash
.venv/bin/python -m unittest discover -s tests -v

# Windows (CMD / PowerShell)
.venv\Scripts\python.exe -m unittest discover -s tests -v
```

## License

[MIT](./LICENSE)
