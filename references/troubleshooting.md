# Troubleshooting

Run diagnostics first to inspect Python, packages, Quarto/Pandoc, LibreOffice, Poppler, fonts, and the active staging path:

```bash
<skill_dir>/scripts/nwp doctor
```

## Microsoft Word Export & Sandbox Issues (macOS)

- **AppleEvents blocked inside sandbox**: keep `build`, `fill`, `verify` sandboxed, and retry only `nwp export` with `BypassSandbox: true`.
- **Word pops a "Grant File Access" dialog**: `word_export.py` resolves staging directories in order:
  1. `--stage-dir <dir>` or `$NWP_STAGE_DIR`
  2. `~/Library/Group Containers/UBF8T346G9.Office/TemporaryItems/agy_word_stage` (if writable)
  3. `~/Library/Caches/native-word-publisher/_word_stage` (persistent OS cache)

  Keep the active `_word_stage/` folder and its 3 fixed filenames (`stage_in.docx`, `stage_out.pdf`, `stage_emb.docx`) intact. Grant Word folder access once on first export; subsequent runs remain zero-popup.
- **No Microsoft Word installed (Linux / Windows / headless macOS)**: pass `--pdf-engine libreoffice` (or rely on `--pdf-engine auto`, which selects LibreOffice automatically) and omit `--embed-fonts`.

## Fonts & Embedding

- **Newly installed fonts ignored by Word (macOS)**: quit and relaunch Word after installing `.ttf` files.
- **Fonts not embedded (`embedded_font_files=0`)**: confirm `--embed-fonts` was passed with `--pdf-engine word`, and verify fonts are static TrueType (`.ttf`, `fsType=0`), not variable or restricted fonts.
- **Matplotlib SVG text shifts on another OS**: use `nwp_plot.apply_journal_style()` (`svg.fonttype = "path"`) via `nwp python`.

## `nwp verify` Failures

- **`no_sentinels` failed**: an unmatched `@@CALLOUT` or `@@NWP_` marker survived post-processing — check malformed nested blockquotes or fenced Divs in the Markdown source.
- **`no_update_fields_prompt` or `no_dirty_fields` failed**: `w:updateFields` in `word/settings.xml` or `w:fldChar[@w:dirty="true"]` in `word/document.xml` (which triggers Word's modal "update fields?" dialog on open) is present. Rebuild with `nwp build` or sanitize through `nwp export`.
- **`expect_svg_count` or `svg_dual_track_consistent` failed**: confirm every vector figure has a matching `.svg` file next to the referenced image path.
- **`rels_targets_exist` or `drawing_rids_valid` failed**: inspect reported relationship IDs before opening in Word.
