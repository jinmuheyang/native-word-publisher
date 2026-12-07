# Themes, Custom Theme JSON, and Cover/TOC Shells

## Built-in Themes

Run `<skill_dir>/scripts/nwp themes` to inspect the live catalog from `resources/themes/*.json`.

| Theme | Best Fit | Notes |
|---|---|---|
| `journal_pro` *(default)* | Academic papers, thesis proposals, advisor briefings | Monochrome ink, LaTeX abstract, `threeparttable`, embeddable open-source TTFs (`Noto Serif SC` + `STIX Two` + `LXGW WenKai GB` + `IBM Plex Mono`). |
| `oxbridge` | Humanities/monograph long reports | Warm ivory & burgundy accents, `Songti SC` + `Palatino Linotype`. |
| `editorial` | Technical whitepapers, architecture RFCs | Sans headings + serif body, slate teal accent, no first-line indent. |
| `modern` | Engineering briefings, weekly updates | `DengXian` + `Aptos`, navy tint, no first-line indent. |
| `academic` | Traditional Chinese university thesis aesthetic | `SimSun` + `DengXian` + `FangSong`, Oxford blue. |
| `journal` | Local-only Top Journal Minimal using system fonts | `Songti SC` + `Cambria`. |

- Pass `--no-indent` for English papers or technical specifications without Chinese 2-char first-line indent.
- Pass `--kicker "<UPPERCASE LABEL>"` for `editorial`, `oxbridge`, or `modern` mastheads.

## Customizing a Theme (`--theme-json`)

Copy [resources/themes/journal_pro.json](../resources/themes/journal_pro.json) into your project, adjust values, and pass `--theme-json <custom.json>`:

- `sizes_half_pt`: half-points (`20` = 10 pt, `16` = 8 pt).
- `page.*_dxa`: twips (`1 cm ≈ 567 dxa`; A4 = `11906 × 16838`).
- `typography.*_line`: 240ths of a single line (`240` = 1.0×, `314` ≈ 1.31×).
- `typography.first_line_chars`: hundredths of a character (`200` = 2 chars, `0` = none).
- `colors.*`: 6-digit uppercase hex without `#`.

## Cover Page + Auto-TOC Shell (`--cover-json`)

Pass `--cover-json <cover.json>` to `nwp build` (add `--no-toc` for cover only) to assemble a 3-section document:

1. **Section 1 (Cover)**: centered minimalist academic cover, no header/footer.
2. **Section 2 (Auto-TOC)**: heading `目  录` + native clickable Word TOC field (levels 1–3), lowercase Roman page numbers (`i, ii`).
3. **Section 3 (Body)**: Arabic page numbers restarting at `1`, with running header/footer.

Starter schema: [examples/cover_sample.json](../examples/cover_sample.json).

To attach a cover/TOC shell to an already-built `.docx` without recompiling Markdown:

```bash
<skill_dir>/scripts/nwp python <skill_dir>/scripts/shell_assembler.py add-cover \
  <body.docx> <skill_dir>/resources/themes/journal_pro.json <cover.json> --out <shelled.docx>
```
