---
name: native-word-publisher
description: >-
  Build, fill, and edit Word (.docx) and PDF documents. Use for Markdown/Quarto
  to styled .docx, matching .docx/.dotx/.pdf or journal/thesis templates,
  filling blank or Jinja2 Word forms, surgical edits to existing .docx files,
  Typst/matplotlib SVG figures in Word, or .docx PDF export and font embedding.
---

# Native Word Publisher

## CLI & Sandbox

Invoke [scripts/nwp](./scripts/nwp) (or [scripts/nwp.cmd](./scripts/nwp.cmd) on Windows) directly using its resolved literal path and subcommand:

- **First-time setup**: `<skill_dir>/scripts/nwp setup` (Windows: `<skill_dir>\scripts\nwp.cmd setup`)
- **Discovery**: `<skill_dir>/scripts/nwp <subcommand> --help`, `nwp themes`, `nwp doctor`.
- **Temp preview dirs**: use `/tmp/<name>` on macOS/Linux or `%TEMP%\<name>` on Windows (shown as `<tmp>/<name>` below).
- **Sandbox split**: run every `nwp` subcommand sandboxed. On macOS, run `nwp export` sandboxed first; retry only that single `export` command outside the sandbox if Microsoft Word AppleEvents is blocked. (`--pdf-engine libreoffice` runs sandboxed everywhere.)
- **Word staging folder**: keep `<skill_dir>/_word_stage/` intact across runs so macOS Word's one-time folder grant stays zero-popup.

## Workflow Selection

### Branch 1: Templates, Forms, or Named Journal / University Formats

- **Named journal, conference, or university (no file uploaded)**: read [references/template-workflows.md](./references/template-workflows.md) (**Workflow D**) before proceeding.
- **Template, blank form, or sample PDF uploaded**: classify first:
  ```bash
  <skill_dir>/scripts/nwp analyze <uploaded_file> [--preview-dir <tmp>/nwp_tpl_preview]
  ```
  Route by `kind`:
  - `style_and_shell_template` (`.docx`/`.dotx`), `fixed_form` (blank `.docx` form), or `pdf_reference` (sample PDF) → read [references/template-workflows.md](./references/template-workflows.md) (**Workflows A–C**).
  - `docxtpl_template` (Jinja2 `{{ var }}` `.docx` form) → read [references/docxtpl-forms.md](./references/docxtpl-forms.md).

### Branch 2: Markdown / Quarto → Styled Word

1. **Theme selection**: when running interactively with no theme or complete styling spec provided, ask **one single-choice question** and **wait for the user's reply before compiling**. Use the host's native option-picker when available (otherwise a short numbered list), place the best-fitting preset first as recommended, list the 6 built-in themes from `nwp themes` / [references/themes-and-covers.md](./references/themes-and-covers.md) with brief descriptions, and include a **Custom / Template** option (`--style-override`/`--set` or Branch 1 template lookup).
2. **Load references needed for this document**:
   - Authoring layout directives, info cards, callouts, `threeparttable`, OMML math, or Quarto citations → read [references/markdown-authoring.md](./references/markdown-authoring.md).
   - Exact fonts, Chinese sizes (`小四`/`三号`), fixed line spacing, margins, heading rules, or table styles → read [references/style-overrides.md](./references/style-overrides.md).
   - Built-in theme flags (`--kicker`/`--subtitle`/`--no-indent`, default `business`), `--theme-json`, or `--cover-json` Cover + Auto-TOC shells → read [references/themes-and-covers.md](./references/themes-and-covers.md).
3. **Compile**:
   ```bash
   <skill_dir>/scripts/nwp build <input.md|qmd> --theme <theme> \
     [--style-override <ov.json>] [--set body.size=小四 --set body.line_spacing=exact:22pt] \
     --out <output.docx>
   ```

### Branch 3: Surgical Editing of Existing `.docx` (`inspect` + `patch`)

When refining an existing `.docx` or fixing layout defects spotted during visual review, read [references/surgical-editing.md](./references/surgical-editing.md):

```bash
<skill_dir>/scripts/nwp inspect <doc.docx> [--audit]
<skill_dir>/scripts/nwp patch <doc.docx> --ops <ops.json> --dry-run
<skill_dir>/scripts/nwp patch <doc.docx> --ops <ops.json> --out <patched.docx>
```

### Branch 4: Dual-Track SVG Figures (`asvg:svgBlip`)

Read [references/figures.md](./references/figures.md). Emit paired `<stem>.svg` + 300 DPI `<stem>.png` via `nwp fig-typst` (Typst) or `nwp python` (matplotlib + `nwp_plot`), inspect each figure PNG before building, and reference either file in Markdown (`nwp build` embeds both automatically). Pass `--expect-svg N` in the Completion Gate below.

## Export & Completion Gate

Complete every step across all branches before reporting done:

1. **Export PDF**:
   ```bash
   <skill_dir>/scripts/nwp export <output.docx> --pdf <output.pdf> [--embed-fonts]
   ```
   `--pdf-engine auto` selects silent MS Word on macOS and LibreOffice elsewhere. Add `--embed-fonts` only for final macOS MS Word deliverables.
2. **Integrity verification (`exit 0`)**:
   ```bash
   <skill_dir>/scripts/nwp verify <output.docx> \
     --pdf <output.pdf> --preview-dir <tmp>/nwp_preview [--expect-svg N] [--expect-fonts]
   ```
   If `export`, font embedding, or `verify` fails (or an externally edited `.docx` needs `nwp sanitize`), read [references/troubleshooting.md](./references/troubleshooting.md).
3. **Every-page visual audit**: inspect every rendered PNG listed by `verify` using your image-viewing tool (e.g. `read_file`, `view_image`, `Read`) for orphan headings, clipped or overflowing tables/figures, awkward breaks, or font fallbacks. If any defect appears, fix via `nwp patch` (or source/override edits), re-export, and re-verify until clean, then delete `<tmp>/nwp_preview`.
