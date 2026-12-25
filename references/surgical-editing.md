# Surgical Post-Build Editing (`nwp inspect` & `nwp patch`)

Use this loop when refining an existing `.docx` or fixing page-level defects spotted during visual review (orphan heading, oversized chart, cramped table column, misplaced signature, or exact wording edit) without rebuilding from scratch.

## 1. Inspect the Document Map

```bash
<skill_dir>/scripts/nwp inspect <doc.docx>          # Compact structural summary
<skill_dir>/scripts/nwp inspect <doc.docx> --audit  # Also flag heading indents, mixed indents, broken REF/dirty fields, missing styles
<skill_dir>/scripts/nwp inspect <doc.docx> --json   # Machine-readable outline
```

Outputs section dimensions (`S[i]`), tables (`T[i]` with rows×cols and column width percentages), images (`IMG[i]` with width×height in cm and `svg_blip` status), and indexed paragraphs (`P[i]` with style, alignment, page-break flags, and text preview).

## 2. Dry-Run, Then Apply Surgical Patch Operations

Pass a JSON list via `--ops ops.json` (starter in [examples/patch_ops_sample.json](../examples/patch_ops_sample.json); recommended on Windows CMD/PowerShell to avoid inline JSON quoting issues) or one-off `--op '<json>'`. Always run `--dry-run` first and confirm every operation matches the expected target(s) (`matched > 0`) before writing `--out`:

```bash
<skill_dir>/scripts/nwp patch <doc.docx> --ops ops.json --dry-run
<skill_dir>/scripts/nwp patch <doc.docx> --ops ops.json --out <patched.docx>
<skill_dir>/scripts/nwp patch <doc.docx> \
  --op '{"op":"resize_image","target":{"image":0},"width":"80%"}' \
  --out <patched.docx>
```

### Supported Operations

| `op` | Target Selector | Key Parameters |
|---|---|---|
| `insert_page_break` | `{"para": i}` / `{"heading": "substr"}` / `{"table": i}` / `{"match": "regex"}` | `position`: `"before"` (default) or `"after"` |
| `style_paragraph` | `para` / `heading` / `match` | `align`, `space_before`, `space_after`, `line_spacing`, `first_line_chars`, `first_line_indent`, `keep_next`, `keep_lines`, `page_break_before`, `p_style`, `font_cjk`, `font_latin`, `font`, `size`, `color`, `bold`, `italic`, `bg` |
| `replace_text` | Optional `target` (omit for whole doc) | `find`, `replace`, `regex` (`false` default). Preserves original run formatting across split runs. |
| `resize_image` | `{"image": i}` | `width` (`"12cm"` or `"80%"` of content width) or `scale` (`0.85`). Scales height proportionally and preserves `asvg:svgBlip`. |
| `style_table` | `{"table": i}` | `widths` (`[20, 50, 30]` or `["3cm","8cm","4cm"]`), `style` (`booktabs`/`grid`/`minimal_rows`), `border_color`, `border_strong_color`, `repeat_header`, `align`, `cells`: list of `{"row": r\|"*", "col": c\|"*", "bg", "align", "bold", "italic", "color", "size", "text"}` |
| `set_header_footer` | — | `part`: `"header"` or `"footer"`, optional `member` (e.g. `word/header2.xml`), plus `text` or `find`+`replace` |
| `delete_paragraph` | `{"para": i}` or `{"match": "regex"}` | Removes stray blank or orphan paragraphs cleanly |

After writing `--out`, complete the **Export & Completion Gate** in [SKILL.md](../SKILL.md) and confirm every affected page resolves the target defect with no layout regressions.
