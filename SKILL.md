---
name: native-word-publisher
description: >-
  Publish and refine native Word (.docx) and PDF documents locally across platforms.
  Use when converting Markdown/Quarto with prompt-driven typography or custom style
  overrides, matching user-uploaded .docx/.dotx/.pdf templates or institutional layouts,
  filling blank or Jinja2 Word forms, applying surgical layout edits to existing .docx
  files, embedding dual-track Typst/matplotlib SVG figures, or running silent Word PDF
  export and TrueType font embedding.
---

# Native Word Publisher

Cross-platform native `.docx` publishing & surgical editing engine: editable OMML math, prompt-driven typography overrides, Markdown layout directives, dual-track `asvg:svgBlip` vector SVG + PNG, user-template reproduction (`.docx`/`.dotx`/`.pdf`), blank & Jinja2 form filling, and visual-feedback surgical OOXML patching.

## CLI Entrypoint & Sandbox Split

Invoke the bundled launcher [scripts/nwp](./scripts/nwp) directly using its resolved path + subcommand (avoid shell variable wrappers):

- **First-time bootstrap**: `<skill_dir>/scripts/nwp setup`
- **Discovery**: `<skill_dir>/scripts/nwp <subcommand> --help`, `nwp themes`, `nwp doctor`.
- **Sandbox split**: run `analyze`, `extract-template`, `build`, `inspect`, `patch`, `fill`, `fill-form`, `sanitize`, `fig-typst`, `python`, `verify`, `themes`, and `doctor` sandboxed. On macOS, run `export` (Microsoft Word AppleEvents) sandboxed first; retry only that single `export` command outside the sandbox if AppleEvents is blocked. (`--pdf-engine libreoffice` runs sandboxed everywhere.)

## Workflow Selection

### Branch 1: User-Uploaded or Named Institutional / Journal Template (`.docx` / `.dotx` / `.pdf`)

- **If the user names a specific journal, conference, or university WITHOUT uploading a template** (e.g., IEEE, Elsevier, Nature, Springer, 计算机学报, XX大学学位论文): offer to either (1) use a template file the user uploads, or (2) locate and download the **official Word template (`.docx`/`.dotx`) or Author Guidelines PDF** from the publisher/university's official website (ask before external downloads if required by host rules). Once obtained, run `nwp analyze` below; if no official Word template exists, fall back to `--theme journal_general` (or `thesis`) + `--style-override` matching the published guidelines.
- **When a template or sample file is present**, always classify first so the right engine runs automatically (read [references/template-workflows.md](./references/template-workflows.md)):

```bash
<skill_dir>/scripts/nwp analyze <uploaded_file> [--preview-dir /tmp/nwp_tpl_preview]
```

Route by `kind`:
- **`style_and_shell_template`** (`.docx`/`.dotx` thesis, report, journal):
  ```bash
  <skill_dir>/scripts/nwp build <input.md|qmd> --from-template <tpl.docx|dotx> \
    [--keep-frontmatter --frontmatter-map <fm.json>] [--strip-md-heading-nums] \
    [--style-override <ov.json> | --set k=v ...] --out <output.docx>
  ```
- **`fixed_form`** (blank official `.docx` form with NO `{{}}` tags):
  ```bash
  <skill_dir>/scripts/nwp fill-form <form.docx> --data <slots.json> --out <filled.docx>
  ```
- **`docxtpl_template`** (Jinja2 `{{ var }}` `.docx` form — read [references/docxtpl-forms.md](./references/docxtpl-forms.md)):
  ```bash
  <skill_dir>/scripts/nwp fill --template <form.docx> --data <data.json> --out <filled.docx>
  ```
- **`pdf_reference`** (PDF sample): pass `--emit-override candidate.json --preview-dir /tmp/nwp_tpl_preview`, inspect preview PNGs via `read_file`, refine `candidate.json`, and run Branch 2 with `--style-override`.

### Branch 2: Markdown / Quarto → Custom-Styled Word & PDF

1. **Interactive theme selection (ask once only when needed)**:
   - **Skip asking** if the user uploaded a template/sample or named a specific journal/university template (Branch 1), already specified a theme name or complete styling requirements in text, is refining an existing `.docx` (Branch 3), explicitly asked to run without prompting, or is in a non-interactive session.
   - **Otherwise**, before compiling, ask **one concise single-choice question** using the host agent's native interactive option-picker / question dialog when available (falling back to a short numbered list in chat). Place the best-fitting theme for the document first as recommended, include the 6 practical built-in themes with brief plain-language descriptions (`business`, `briefing`, `gov_official`, `thesis`, `tech_spec`, `journal_general` — see [references/themes-and-covers.md](./references/themes-and-covers.md)), plus a **Custom / Upload or fetch official template** option (custom `--style-override`/`--set`, or upload/fetch a specific journal/institution template via Branch 1).
2. Read [references/markdown-authoring.md](./references/markdown-authoring.md) for layout directives (`pagebreak`, `landscape`, `meta`, `signature`, `keep-together`, per-table `widths`/`style`, inline colored spans) and publishing syntax (`threeparttable`, callouts/warnings, fenced code blocks, OMML).
3. Read [references/style-overrides.md](./references/style-overrides.md) whenever the user specifies exact fonts, Chinese sizes (`小四`/`三号`), fixed line spacing (`exact:22pt`), margins (`2.54cm`), heading rules, or table styles (including when **Custom** is chosen); read [references/themes-and-covers.md](./references/themes-and-covers.md) for built-in themes (`business` default; legacy v3.0 theme names remain valid CLI aliases) and `--cover-json` Cover + Auto-TOC shells.
4. Compile sandboxed:
   ```bash
   <skill_dir>/scripts/nwp build <input.md|qmd> --theme <theme> \
     [--style-override <ov.json>] [--set body.size=小四 --set body.line_spacing=exact:22pt] \
     --out <output.docx>
   ```
5. Export PDF & embed fonts:
   ```bash
   <skill_dir>/scripts/nwp export <output.docx> --pdf <output.pdf> [--embed-fonts]
   ```
   (`--pdf-engine auto` uses silent MS Word on macOS and LibreOffice elsewhere; omit `--embed-fonts` for rapid drafts or LibreOffice.)

### Branch 3: Iterative Human-Craft Refinement (`inspect` + `patch`)

When refining an existing `.docx` or fixing layout flaws spotted during visual review, read [references/surgical-editing.md](./references/surgical-editing.md):

```bash
<skill_dir>/scripts/nwp inspect <doc.docx> [--audit]
<skill_dir>/scripts/nwp patch <doc.docx> --ops <ops.json> [--dry-run] --out <patched.docx>
```

### Branch 4: Harmonized Vector Figures (`asvg:svgBlip`)

Read [references/figures.md](./references/figures.md). Emit paired `<stem>.svg` + 300 DPI `<stem>.png` and reference either in Markdown — `nwp build` embeds both automatically:
- Typst diagram: `<skill_dir>/scripts/nwp fig-typst <fig.typ> <out-stem>`
- Matplotlib chart: `<skill_dir>/scripts/nwp python <plot.py>` (uses bundled `.venv` + `nwp_plot`)

## Completion Gate

Complete every item before reporting done:

1. **Automated integrity check (sandboxed, exit code `0`)**:
   ```bash
   <skill_dir>/scripts/nwp verify <output.docx> \
     --pdf <output.pdf> --preview-dir /tmp/nwp_preview [--expect-svg N] [--expect-fonts]
   ```
   Confirms valid ZIP/XML, complete `[Content_Types].xml` coverage, strict ECMA-376 OOXML child ordering, unique drawing IDs, valid table structure, balanced fields, zero `@@CALLOUT`/`@@NWP_` sentinels, zero `w:updateFields`/`w:dirty` prompts, zero dangling relationships, exact dual-track SVG count, and embedded fonts. If an externally post-processed `.docx` fails OPC/schema checks, repair it cleanly with `<skill_dir>/scripts/nwp sanitize <output.docx>` before opening in Word.
2. **Every-page visual audit**: inspect every rendered PNG listed by `verify` via `read_file` for orphan headings, clipped/overflowing tables or figures, awkward breaks, or font fallbacks. If any defect appears, fix via `nwp patch` (or source/override edit), re-export, re-verify, then remove `/tmp/nwp_preview`.
3. **Preserve Word staging folder**: keep `<skill_dir>/_word_stage/` intact across runs so macOS Microsoft Word's one-time folder-level grant stays zero-popup (gitignored and removed cleanly if the skill is uninstalled).

## References (Load On Demand)

- [references/template-workflows.md](./references/template-workflows.md) — `analyze`, `extract-template`, `--from-template` (`template-strict`/`template-enhanced`, front-matter preservation), blank form `fill-form`, and PDF reference workflow.
- [references/style-overrides.md](./references/style-overrides.md) — Chinese font sizes, physical length/fixed-leading units, `--style-override` schema, and `--set` dot-paths.
- [references/surgical-editing.md](./references/surgical-editing.md) — `nwp inspect` + `nwp patch` operations for eyes-on-page iterative refinement.
- [references/markdown-authoring.md](./references/markdown-authoring.md) — Layout directives (`pagebreak`, `landscape`, `signature`, per-table `widths`/`style`, inline spans), Colophon, callouts, `threeparttable`, OMML math, and Quarto citations.
- [references/themes-and-covers.md](./references/themes-and-covers.md) — Built-in themes, `--theme-json`, and `--cover-json` Cover + Auto-TOC shells.
- [references/figures.md](./references/figures.md) — Typst diagrams and `nwp_plot` matplotlib recipe for dual-track SVG+PNG.
- [references/docxtpl-forms.md](./references/docxtpl-forms.md) — Jinja2 placeholders and JSON schema for pre-tagged `.docx` forms.
- [references/troubleshooting.md](./references/troubleshooting.md) — Word grant dialogs, LibreOffice fallback, font refresh, sandbox errors, and `verify` failure fixes.
