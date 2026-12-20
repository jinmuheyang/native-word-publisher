# User-Uploaded Template Workflows (`.docx` / `.dotx` / `.pdf`)

When a user supplies a template or sample document, run `nwp analyze` first to detect its exact category and style DNA.

## Step 1: Analyze & Classify

```bash
<skill_dir>/scripts/nwp analyze <template.docx|dotx|pdf> [--preview-dir /tmp/nwp_tpl_preview] [--json]
```

`analyze` automatically classifies the file into one of 4 types and prints the recommended next command:

1. **`style_and_shell_template`** — Word `.docx`/`.dotx` thesis, report, or journal template with custom styles, margins, headers/footers/logos, auto-numbering, or cover sections.
2. **`fixed_form`** — Official blank `.docx` table form (approval form, application, checklist) containing **no** Jinja2 placeholders.
3. **`docxtpl_template`** — Pre-tagged Jinja2 `.docx` template (`{{ var }}` / `{%tr for ... %}`); `analyze` lists every variable and control tag.
4. **`pdf_reference`** — Sample PDF whose visual layout should be matched.

---

## Workflow A: Word Style & Shell Templates (`.docx` / `.dotx`)

Build directly against the template (`.dotx` ContentTypes are normalized automatically):

```bash
<skill_dir>/scripts/nwp build <input.md|qmd> \
  --from-template <user_template.docx|dotx> \
  [--keep-frontmatter --frontmatter-map <replacements.json>] \
  [--strip-md-heading-nums] \
  [--polish-mode template-strict|template-enhanced] \
  [--style-override <ov.json> | --set k=v ...] \
  --out <output.docx>
```

Key behaviors:
- **Authentic style mapping**: maps Pandoc output (`BodyText`, `Heading1`..`Heading4`, etc.) directly to the template's real `styleId`s (including localized Chinese styles like `论文正文` / `一级标题`) while keeping the template's `styles.xml`, `numbering.xml`, `theme1.xml`, `header*.xml`, `footer*.xml`, and header logo media intact.
- **Polish modes**:
  - `template-strict` *(default with `--from-template`)*: stays 100% faithful to the template's own aesthetics (only remapping styles, syncing OMML math size, embedding dual-track SVGs, applying explicit Markdown directives or `--set` deltas, and cleaning field prompts).
  - `template-enhanced`: inherits template page/fonts/headers/headings while enabling `threeparttable` / callout enhancements.
- **Duplicate heading number guard**: when `analyze` reports `auto_numbered_headings`, pass `--strip-md-heading-nums` so Markdown headings like `## 1.2 实验设计` or `# 第一章 绪论` do not duplicate Word's automatic numbering.
- **Preserving cover / front-matter shells**: when `analyze` reports `has_frontmatter: true`, pass `--keep-frontmatter` (and optional `--frontmatter-map fm.json` with `{"Placeholder Title": "Actual Title", ...}`) to splice the template's intact cover/declaration sections ahead of the compiled body with original run formatting preserved.
- **Reusable pack**: run `nwp extract-template <tpl.docx|dotx> --out-dir <pack_dir>` once, inspect `<pack_dir>/template_profile.json`, and pass `--from-template <pack_dir>` on repeated builds.

---

## Workflow B: Blank Official Word Forms Without Jinja2 Tags (`nwp fill-form`)

1. Inspect detected slots and checkboxes from `nwp analyze <form.docx>`:
   - Table slots (`T0_R0_C1` with detected label like `"姓名"`, merged-cell aware via `gridSpan`/`vMerge`)
   - Narrative label-boxes (`mode: "append_after_label"`, e.g. `指导教师意见：`)
   - Colon-blank paragraphs (`P12`, e.g. `填表日期：________`)
   - Checkboxes (`☐ 专业学位`)
2. Write `fill_data.json` (supports `by_label`, `by_slot`, `checkboxes`, or flat key-value pairs; multi-paragraph values accept a list of strings):
   ```json
   {
     "by_label": {
       "姓名": "张三",
       "研究方向": "人工智能与系统架构",
       "指导教师意见": ["同意开题。", "建议补充消融实验。"]
     },
     "checkboxes": {"专业学位": true, "学术学位": false}
   }
   ```
3. Fill preserving all original borders, merges, widths, and cell fonts:
   ```bash
   <skill_dir>/scripts/nwp fill-form <form.docx> --data fill_data.json --out <filled.docx>
   ```
   Then run `nwp export` and `nwp verify` + visual inspection.

---

## Workflow C: PDF Style Reference (`pdf_reference`)

1. Extract layout metrics, fonts, candidate style override, and page screenshots:
   ```bash
   <skill_dir>/scripts/nwp analyze <sample.pdf> \
     --emit-override candidate_override.json \
     --preview-dir /tmp/nwp_pdf_ref
   ```
2. Inspect the PNGs in `/tmp/nwp_pdf_ref` via `read_file` to check visual details that PDF metadata alone cannot capture (heading colors, rules/underlines, indent, table style, header/footer layout), and refine `candidate_override.json`.
3. Build with `nwp build <input.md> --style-override candidate_override.json --out <output.docx>`, export, and visually compare against the sample PDF pages.

---

## Workflow D: Named Journal, Conference, or University Template Lookup

When the user targets a specific journal, conference, or institution (e.g., IEEE Transactions, Elsevier, Nature, Springer, 计算机学报, or a specific university thesis format) without uploading a template file:

1. **Offer both paths clearly**:
   - **Upload local template**: the user uploads the official `.docx` / `.dotx` template or reference `.pdf` directly.
   - **Fetch from official website**: with user approval before external downloads, locate the publisher/journal/university's official Author Guidelines page, download its official Word template (`.docx`/`.dotx`) or formatting guide PDF into the project workspace, and inspect it.
2. **Route into `nwp analyze`**:
   - Official `.docx`/`.dotx` obtained → follow **Workflow A** (`--from-template`, `--keep-frontmatter`, `--strip-md-heading-nums`).
   - Official sample `.pdf` obtained → follow **Workflow C** (`--emit-override` + visual comparison).
   - No official Word template publicly distributed → start from `--theme journal_general` (or `--theme thesis`) and encode the journal's official author guidelines (margins, fonts, sizes, line spacing, heading hierarchy, reference style) into a reusable `--style-override` JSON.
