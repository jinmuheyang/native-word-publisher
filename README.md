# Native Word Publisher

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

[中文文档](./README.zh-CN.md)

**Native Word Publisher** is an open-source, cross-platform [Agent Skill](./SKILL.md) and CLI toolkit (`nwp`) for producing and refining publication-grade **native Microsoft Word (`.docx`)** and **PDF** documents locally — without relying on rigid fixed templates.

Unlike simple Markdown-to-DOCX converters, it combines three pillars:
1. **Prompt-Driven Human-Craft Control**: Override any typographic detail in human units (Chinese font sizes like `小四`/`三号`, `cm`/`pt`, exact fixed leading `exact:22pt`, H1–H4 rules, grid/booktabs tables), embed inline layout directives (`pagebreak`, `landscape` wide sections, `signature`, per-table `widths`, colored inline spans), and run surgical `inspect` → `patch` loops on existing `.docx` files.
2. **Intelligent User-Template Reproduction**: Feed any uploaded `.docx`, `.dotx`, or `.pdf` to `nwp analyze` — it auto-classifies institutional style/shell templates, blank official forms (with zero Jinja2 tagging required), pre-tagged `docxtpl` templates, or PDF references, preserving authentic styles, localized style IDs, logos, headers/footers, numbering, and cover shells.
3. **Publication-Grade Native OOXML & Automated Verification**: Editable OMML math scaled to container context, dual-track `asvg:svgBlip` vector SVG + 300 DPI PNG figures (Typst & matplotlib), zero-popup Microsoft Word PDF export & subsetted TrueType font embedding (macOS) with LibreOffice cross-platform fallback, and a strict `nwp verify` integrity gate.

---

## Platform Support

| Tier | Platform | Capabilities |
|---|---|---|
| **Tier 1 (Full Fidelity)** | **macOS + Microsoft Word** | All core features + zero-popup MS Word field/TOC refresh, subsetted TrueType font embedding (`--embed-fonts`), and MS Word-rendered PDF |
| **Tier 2 (Cross-Platform)** | **macOS / Linux / Windows** | Full `.docx` compilation, template extraction & reproduction, blank form filling, `docxtpl`, `inspect`/`patch`, dual-track SVG embedding, `verify`, and headless LibreOffice PDF export + `pdftoppm` visual inspection |

---

## Quick Installation

### 1. Install as an Agent Skill
Clone into your agent's global or project skills directory (works with Antigravity, Claude Code, Codex, Cursor, etc.):

```bash
# Example for Antigravity
git clone https://github.com/jinmuheyang/native-word-publisher.git \
  ~/.gemini/config/skills/native-word-publisher
```

### 2. Prerequisites & One-Command Bootstrap
Install **Pandoc** (or **Quarto**, which bundles Pandoc + Typst), plus optional **Poppler** (`pdftoppm`, `pdfinfo`, `pdffonts`, `pdftotext`) and **LibreOffice** (for non-Word PDF export):

```bash
# macOS (Homebrew)
brew install pandoc poppler
# Optional: brew install --cask quarto libreoffice

# Ubuntu / Debian
sudo apt-get install -y pandoc poppler-utils libreoffice librsvg2-bin
```

Then bootstrap the skill's isolated Python 3.12+ virtual environment:

```bash
./scripts/nwp setup
./scripts/nwp doctor
```

---

## Key Workflows

### 1. Markdown / Quarto with Prompt-Driven Styling
```bash
# Use default journal_pro theme or override any detail with human units
./scripts/nwp build paper.md \
  --set body.font_cjk=FangSong --set body.size=小四 --set body.line_spacing=exact:22pt \
  --set page.margin_left=3.18cm --set page.margin_right=3.18cm \
  --set table.style=grid \
  --out paper.docx

./scripts/nwp export paper.docx --pdf paper.pdf --embed-fonts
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
```bash
./scripts/nwp inspect thesis_final.docx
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
.venv/bin/python -m unittest discover -s tests -v
```

## License

[MIT](./LICENSE)
