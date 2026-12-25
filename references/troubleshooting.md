# Troubleshooting

Run diagnostics first to inspect Python, packages, Quarto/Pandoc, LibreOffice, Poppler, fonts, and the active staging path (on Windows CMD/PowerShell, use `<skill_dir>\scripts\nwp.cmd` — in PowerShell, prefix with `&`):

```bash
<skill_dir>/scripts/nwp doctor
```

## Microsoft Word Export & Sandbox Issues (macOS)

- **AppleEvents blocked inside sandbox**: keep `build`, `fill`, `verify` sandboxed, and retry only that single `nwp export` command outside the sandbox (using your host's unsandboxed/escalated execution mode).
- **Word pops "发现无法读取的内容 / Word found unreadable content"**: caused by OPC/OOXML structural defects (most commonly a media file like `.png` or custom `header_*.xml` injected without a matching `[Content_Types].xml` `<Default>`/`<Override>`, out-of-order OOXML elements such as `<w:rPr>` before `<w:pPr>` in `styles.xml` or misordered `tblBorders`/`tcMar`/`trPr`/`settings`, or duplicate `wp:docPr`/`pic:cNvPr` IDs). Run `<skill_dir>/scripts/nwp verify <doc.docx>` to pinpoint the defect and `<skill_dir>/scripts/nwp sanitize <doc.docx>` to repair it in-place (`nwp export` also auto-heals the staged copy before opening Word).
- **Word pops a "Grant File Access" dialog**: run `nwp doctor` to check the active Word staging directory (override via `--stage-dir <dir>` or `$NWP_STAGE_DIR`). On a fresh macOS install, Microsoft Word prompts **once** for `<skill_dir>/_word_stage/` on the first export and **once** for `stage_out.pdf` on the first overwrite. After both are granted, subsequent exports across any workspace run silently with zero popups — keep `<skill_dir>/_word_stage/` intact across runs.
- **No Microsoft Word installed (Linux / Windows / headless macOS)**: pass `--pdf-engine libreoffice` (or rely on `--pdf-engine auto`) without `--embed-fonts`.

## Windows Setup & Tool Discovery

- **Quarto / LibreOffice / Poppler reported `MISSING` after install**: `nwp_paths.py` checks `PATH` plus common Windows install directories (`Program Files`, `Program Files (x86)`, `LOCALAPPDATA`, WinGet/Scoop/Chocolatey shims). For custom install paths, add the tool's `bin`/`program` directory to `PATH` (or set `QUARTO_BIN` for Quarto) and re-run `nwp.cmd doctor`.
- **Microsoft Store Python alias or missing Python 3.12+**: `nwp.cmd setup` and `nwp` (Git Bash) skip the non-working Store alias when possible; pass `--python <path-to-python.exe>` if needed.
- **JSON quoting in PowerShell / CMD**: prefer `--ops ops.json` over inline `--op '<json>'` when invoking `nwp.cmd patch`.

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
