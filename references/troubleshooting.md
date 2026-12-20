# Troubleshooting

Run diagnostics first to inspect Python, packages, Quarto/Pandoc, LibreOffice, Poppler, fonts, and the active staging path:

```bash
<skill_dir>/scripts/nwp doctor
```

## Microsoft Word Export & Sandbox Issues (macOS)

- **AppleEvents blocked inside sandbox**: keep `build`, `fill`, `verify` sandboxed, and retry only `nwp export` with `BypassSandbox: true`.
- **Word pops "发现无法读取的内容 / Word found unreadable content"**: caused by OPC/OOXML structural defects (most commonly a media file like `.png` or custom `header_*.xml` injected without a matching `[Content_Types].xml` `<Default>`/`<Override>`, out-of-order OOXML elements such as `<w:rPr>` before `<w:pPr>` in `styles.xml` or misordered `tblBorders`/`tcMar`/`trPr`/`settings`, or duplicate `wp:docPr`/`pic:cNvPr` IDs). Run `<skill_dir>/scripts/nwp verify <doc.docx>` to pinpoint the defect and `<skill_dir>/scripts/nwp sanitize <doc.docx>` to repair it in-place (`nwp export` also auto-heals the staged copy before opening Word).
- **Word pops a "Grant File Access" dialog**: `word_export.py` resolves staging directories in order:
  1. `--stage-dir <dir>` or `$NWP_STAGE_DIR`
  2. `<skill_dir>/_word_stage` (default, gitignored, removed cleanly when uninstalling the skill)
  3. `~/Library/Group Containers/UBF8T346G9.Office/TemporaryItems/agy_word_stage` (if writable)
  4. `~/.native-word-publisher/_word_stage` (fallback only when `<skill_dir>` is read-only)

  On a fresh macOS install, Microsoft Word may prompt **once** for `<skill_dir>/_word_stage/` on the first export and **once** for `stage_out.pdf` on the first overwrite. After both are granted, all subsequent exports (PDF + `--embed-fonts`, across any workspace) run silently in ~2 seconds with zero popups. Keep `<skill_dir>/_word_stage/` intact across runs.
- **No Microsoft Word installed (Linux / Windows / headless macOS)**: pass `--pdf-engine libreoffice` (or rely on `--pdf-engine auto`, which selects LibreOffice automatically) and omit `--embed-fonts`.

## Fonts & Embedding

- **Newly installed fonts ignored by Word (macOS)**: quit and relaunch Word after installing `.ttf` files.
- **Fonts not embedded (`embedded_font_files=0`)**: confirm `--embed-fonts` was passed with `--pdf-engine word`, and verify fonts are static TrueType (`.ttf`, `fsType=0`), not variable or restricted fonts.
- **Matplotlib SVG text shifts on another OS**: use `nwp_plot.apply_journal_style()` (`svg.fonttype = "path"`) via `nwp python`.

## `nwp verify` Failures

- **`no_sentinels` failed**: an unmatched `@@CALLOUT` or `@@NWP_` marker survived post-processing — check malformed nested blockquotes or fenced Divs in the Markdown source.
- **`no_update_fields_prompt` or `no_dirty_fields` failed**: `w:updateFields` in `word/settings.xml` or `w:fldChar[@w:dirty="true"]` in `word/document.xml` (which triggers Word's modal "update fields?" dialog on open) is present. Rebuild with `nwp build` or sanitize through `nwp export`.
- **`expect_svg_count` or `svg_dual_track_consistent` failed**: confirm every vector figure has a matching `.svg` file next to the referenced image path.
- **`all_parts_have_content_type`, `ooxml_schema_order`, `drawing_ids_unique`, or `table_structure_valid` failed**: run `<skill_dir>/scripts/nwp sanitize <doc.docx>` to repair missing `[Content_Types].xml` declarations, ECMA-376 child-element ordering, duplicate drawing IDs, or cells missing trailing `<w:p>` before opening in Microsoft Word.
- **`rels_targets_exist` or `drawing_rids_valid` failed**: inspect reported relationship IDs before opening in Word.
