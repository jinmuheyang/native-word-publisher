# Dual-Track SVG Figures (`asvg:svgBlip`)

When paired `<stem>.svg` and 300 DPI `<stem>.png` live in the same directory, referencing either in Markdown causes `nwp build` to embed native Office vector `asvg:svgBlip` with the PNG as fallback.

## 1. Architecture / Flow / Block Diagrams (Typst)

Compile both `.svg` and 300 DPI `.png` in one command via Quarto's bundled Typst:

```bash
<skill_dir>/scripts/nwp fig-typst <fig.typ> <figures/fig>
```

Match diagram fonts to the active document theme:
- **Default `journal_general` / `thesis`** (MS Word native fonts): `("Times New Roman", "SimSun", "Songti SC")`, math `"Cambria Math"`, code `("Consolas", "SimSun", "Songti SC")`.
- **Default `business` / `briefing` / `tech_spec`** (sans-serif): `("Aptos", "Microsoft YaHei", "PingFang SC")`, code `("Consolas", "Microsoft YaHei", "PingFang SC")`.
- **Optional open-source serif override stack** (when `--embed-fonts` + `STIX Two` / `Noto Serif SC` overrides are enabled): `("STIX Two Text", "Noto Serif SC")`, math `"STIX Two Math"`, code `("IBM Plex Mono", "Noto Serif SC")`.

Starter Typst preamble (default academic themes):

```typst
#set page(width: 180mm, height: auto, margin: 2mm, fill: white)
#set text(font: ("Times New Roman", "SimSun", "Songti SC"), size: 8pt, fill: rgb("#18181B"), lang: "zh")
#show math.equation: set text(font: "Cambria Math", size: 8pt)
#show raw: set text(font: ("Consolas", "SimSun", "Songti SC"), size: 7.2pt, fill: rgb("#273444"))
```

Keep diagram width within ~165–205 mm (`journal_general` wide-bleed width is ~166 mm).

## 2. Data Charts & Plots (matplotlib + `nwp_plot`)

Run plotting scripts through `nwp python` (Windows: `nwp.cmd python`; uses the skill `.venv`, sets a writable `MPLCONFIGDIR` — `/tmp/mpl_cache` on macOS/Linux or `%TEMP%\mpl_cache` on Windows — and puts `nwp_plot` on `PYTHONPATH`):

```python
import matplotlib.pyplot as plt
from nwp_plot import JOURNAL_PALETTE, apply_journal_style, save_dual_track

apply_journal_style(font_size=9.0)

fig, ax = plt.subplots(figsize=(6.4, 3.4))
ax.bar(["Baseline", "Ours"], [18.4, 5.2], color=[JOURNAL_PALETTE["muted"], JOURNAL_PALETTE["prussian"]])
ax.set_ylabel("Latency (ms)")
ax.grid(axis="y")

save_dual_track(fig, "figures/perf_comparison")
```

Run sandboxed:

```bash
<skill_dir>/scripts/nwp python plot_figures.py
```

`apply_journal_style()` registers local user/system fonts, applies the publication serif fallback chain (`STIX Two Text` → `Noto Serif SC` → `Songti SC` → `SimSun` → `Microsoft YaHei` → `DejaVu Sans`), sets `mathtext.fontset = "stix"`, and sets `svg.fonttype = "path"` (converts glyphs to vector outlines so SVG text renders identically across OSes).

## Completion Check

Before running `nwp build`, inspect every generated `<stem>.png` using your image-viewing tool (e.g. `read_file`, `view_image`, `Read`) for clipped labels, text overlap, or font fallback. Pass `--expect-svg N` in `nwp verify` to confirm every figure embedded as dual-track SVG.
