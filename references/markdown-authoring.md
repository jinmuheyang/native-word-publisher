# Markdown & Quarto Authoring Conventions & Layout Directives

The pipeline's `semantic_docx.lua` filter and `polish_docx.py` post-processor convert standard Markdown / Quarto constructs and layout directives into native Word structures.

## Title, Masthead, and Headings

- Start with a single `# Title`; pass `--subtitle`, `--kicker`, `--header-left`, and `--header-right` explicitly via CLI flags (blank by default across themes).
- `##` / `###` / `####` automatically enable `keepNext` and `keepLines` to prevent orphan headings.

## Layout Directives (Per-Element Fine Control)

Use standard Pandoc Fenced Divs and Spans whenever a section, table, paragraph, or phrase needs localized layout control (directives nest cleanly, e.g. `.table` inside `.landscape`):

- **Explicit page break**:
  ```markdown
  ::: {.pagebreak}
  :::
  ```
- **Landscape wide-page section** (automatically switches to landscape A4 and returns to portrait after the closing `:::`; tables inside automatically expand to landscape width):
  ```markdown
  ::: {.landscape}
  ## Appendix: Wide Benchmark Table
  ...
  :::
  ```
- **Right/center/left alignment, signature block, & keep-together**:
  ```markdown
  ::: {.signature}
  Research Lab Name

  Date: December 2026
  :::

  ::: {.keep-together}
  Paragraph 1 and Paragraph 2 stay on the same page.
  :::
  ```
  Also supports `.align-right`, `.align-center`, `.align-left` (with optional `before="12pt"` / `after="6pt"` attributes).
- **Per-table style & exact column widths**:
  ```markdown
  ::: {.table style="grid" widths="20,50,30" bleed="false" header-bg="#F3F4F6"}
  | ID | Description | Score |
  |---|---|---:|
  | A1 | Full-grid table with exact 20/50/30 widths | 98.4 |
  :::
  ```
  `style` accepts `booktabs`, `grid`, `minimal_rows`, `modern_tinted`, or `business_clean`.
- **Metadata / document info card** (2-column or 4-column key-value block for proposals, meeting minutes, or PRDs):
  ```markdown
  ::: {.meta}
  | | | | |
  |---|---|---|---|
  | 会议主题 | Q4 架构评审 | 会议时间 | 2026-12-20 14:00 |
  | 主持人 | 张明 | 参会人 | 研发、产品、测试 |
  :::
  ```
  *(A blank header row is stripped automatically; 2-column tables headed `项目 | 内容`, `基本信息 | 内容`, `文档信息 | 内容`, `会议信息 | 内容`, or `Item | Value` are also detected automatically without wrapping in `::: {.meta}`.)*
- **Inline styled spans**:
  ```markdown
  Keep [critical warning text]{color="#B91C1C" bold="true" size="11pt"} highlighted inline.
  ```
  Supports `color`, `bold`, `italic`, `size` (pt or Chinese size), `font` / `font-cjk` / `font-latin`, and `bg`.

## Colophon Metadata Block

Write a 2-column pipe table whose header is `项目 | 内容`, `字段 | 内容`, `项目 | 说明`, or `Item | Value`. The header row is stripped and styled as a borderless academic colophon; `<br>` converts to native Word line breaks.

## Abstract, Callouts & Fenced Code Blocks

- **First `>` blockquote**: rendered as the inset LaTeX double-hairline abstract in `journal_general` and `thesis`, or as a left-accented executive summary card in `business`, `briefing`, and `tech_spec`.
- **Semantic callout Divs** `::: {.callout title="标题"}`, `.summary`, `.note`, and `.warning` (amber left bar + warm tint): rendered as seamless 1×1 native Word container tables supporting nested lists and `$...$` math.
- **Fenced code blocks** (` ```python ... ``` `): styled automatically with the theme's `SourceCode` monospace box (light shading, thin left rule, zero first-line indent).

## `threeparttable` Three-Line Tables

Place `: 表 1 标题（实验条件说明，满 12 字自动拆至表底注）` (or `: Table 1 ...`) directly below the pipe table:
- Only `表 X` / `Table X` (and `图 X` / `Figure X` / `Fig. X`) is bolded.
- Trailing full-width `（...）` ≥ 12 chars moves below the table as an 8pt `注：...` footnote.
- Tables with ≥ 6 columns receive symmetrical wide bleed and automatic sub-lines for parenthetical cell notes.

## Native OMML Math & Quarto Citations

- Standard `$...$` / `$$...$$` compiles to editable Word OMML normalized to the theme math font and container text size.
- Use `.qmd` with `--bibliography <refs.bib> --csl <style.csl>` for citations (`[@key]`) and cross-references (`@fig-arch`, `@tbl-perf`). Existing YAML frontmatter is preserved via `--metadata-file`.
