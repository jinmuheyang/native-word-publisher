# Themes, Custom Theme JSON, and Cover/TOC Shells

## Built-in Practical Themes

Run `<skill_dir>/scripts/nwp themes` to inspect the live catalog from `resources/themes/*.json`. All 6 presets use **cross-platform Microsoft Word native fonts** (bundled in both Windows and macOS Word) so deliverables open identically without layout shift.

| Theme | Best Fit | Key Typography & Structural Details |
|---|---|---|
| `business` *(default)* | Client proposals, business reports, consulting deliverables, bids | `Microsoft YaHei` + `Aptos` (10.5pt 五号, 1.35×, no indent), navy header bar (`--kicker`/`--subtitle`), 2/4-col `::: {.meta}` info cards, navy-header `business_clean` tables, `第 X 页 / 共 Y 页` footer. |
| `briefing` | Weekly/monthly updates, meeting minutes, project reviews, 1-page memos | Compact margins (2.0×2.2cm), `Microsoft YaHei` + `Aptos` (10.5pt, 1.25×, no indent), two-tone blue-numbered H2 sections for fast scanning, compact info strip, tinted action-item tables. |
| `gov_official` | Chinese official documents, notices, directives, formal reports (GB/T 9704) | GB/T 9704 margins (3.7/3.5/2.8/2.6cm), `STZhongsong` 二号 centered title, `FangSong` 三号 fixed `exact:28pt` body (2-char indent), `SimHei`/`KaiTi`/`FangSong` 2-char-indented headings, optional red letterhead (`--kicker "发文机关"` + `--subtitle "发文字号"`), grid tables, `— 1 —` footer (`gov_dash_page`). |
| `thesis` | Chinese university theses, proposals (开题报告), course papers, grant narratives | Standard thesis margins (2.54×3.0cm), `SimSun` 小四 + `Times New Roman` (`exact:22pt`, 2-char indent), `SimHei` 三号/四号/小四 monochrome headings, `Cambria Math`, black three-line `booktabs`/`threeparttable`, plain Arabic page numbers. |
| `tech_spec` | Architecture RFCs, PRDs, API/parameter specs, technical whitepapers | Wide content margins (2.2cm), `Microsoft YaHei` + `Aptos` + `Consolas` (10.5pt, no indent), shaded `SourceCode` blocks + inline code pills, `.warning` amber callouts, tinted parameter tables. |
| `journal_general` | General Chinese/English journal manuscripts, preprints, advisor briefings | Monochrome ink, `SimSun` + `Times New Roman` (10.5pt 五号, 2-char indent; pass `--no-indent` for English), `KaiTi` LaTeX double-hairline abstract, `Cambria Math`, `threeparttable` three-line tables, `— X / Y —` footer. *(If targeting a specific journal/conference, upload or fetch its official template via Branch 1 instead.)* |

- **Legacy CLI aliases** (still accepted by `--theme` for backward compatibility):
  `journal_pro` / `journal` / `oxbridge` → `journal_general`; `academic` → `thesis`; `editorial` → `business`; `modern` → `tech_spec`.
- **Optional open-source embeddable fonts (`--embed-fonts`)**: if you want the static open-source serif stack (`Noto Serif SC` + `STIX Two Text/Math` + `LXGW WenKai GB` + `IBM Plex Mono`) on `journal_general`, pass `--set body.font_cjk="Noto Serif SC" --set body.font_latin="STIX Two Text" --set headings.font_cjk="Noto Serif SC" --set headings.font_latin="STIX Two Text" --set math.font="STIX Two Math" --set code.font_latin="IBM Plex Mono"`.
- Pass `--no-indent` for English papers or technical specifications without Chinese 2-char first-line indent.
- Pass `--kicker "<LABEL>"` (and optional `--subtitle`) for `business`, `briefing`, `tech_spec` mastheads, or for the red agency letterhead (`--kicker`) + document issue number (`--subtitle`) in `gov_official`.

## Customizing a Theme (`--theme-json`)

Copy [resources/themes/business.json](../resources/themes/business.json) (or any preset) into your project, adjust values, and pass `--theme-json <custom.json>`:

- `sizes_half_pt`: half-points (`21` = 10.5 pt 五号, `24` = 12 pt 小四, `32` = 16 pt 三号).
- `page.*_dxa`: twips (`1 cm ≈ 567 dxa`; A4 = `11906 × 16838`).
- `typography.*_line`: 240ths of a single line (`240` = 1.0×, `324` = 1.35×) when `body_line_rule="auto"`, or twips (`440` = 22pt, `560` = 28pt) when `body_line_rule="exact"`.
- `typography.first_line_chars`: hundredths of a character (`200` = 2 chars, `0` = none).
- `colors.*`: 6-digit uppercase hex without `#`.

## Cover Page + Auto-TOC Shell (`--cover-json`)

Pass `--cover-json <cover.json>` to `nwp build` (add `--no-toc` for cover only) to assemble a 3-section document:

1. **Section 1 (Cover)**: centered minimalist cover, no header/footer.
2. **Section 2 (Auto-TOC)**: heading `目  录` + native clickable Word TOC field (levels 1–3), lowercase Roman page numbers (`i, ii`).
3. **Section 3 (Body)**: Arabic page numbers restarting at `1`, with running header/footer.

Starter schema: [examples/cover_sample.json](../examples/cover_sample.json).

To attach a cover/TOC shell to an already-built `.docx` without recompiling Markdown:

```bash
<skill_dir>/scripts/nwp python <skill_dir>/scripts/shell_assembler.py add-cover \
  <body.docx> <skill_dir>/resources/themes/thesis.json <cover.json> --out <shelled.docx>
```
