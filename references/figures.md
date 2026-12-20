# Harmonized Vector Figures (Dual-Track `asvg:svgBlip`)

`nwp build` automatically injects native Office vector `asvg:svgBlip` alongside a 300 DPI PNG fallback whenever paired `<stem>.svg` and `<stem>.png` live in the same directory:

- Reference either `![图 1 架构图](figures/arch.svg)` or `![图 1 架构图](figures/arch.png)` in Markdown.
- Modern Word (Mac/Windows 2019+/365) renders the infinite-DPI SVG; legacy viewers fall back cleanly to the 300 DPI PNG.
- Always verify embedded SVG count with `nwp verify <out.docx> --expect-svg N`.

## 1. Architecture / Flow / Block Diagrams (Typst)

Compile both `.svg` and 300 DPI `.png` in one command via Quarto's bundled Typst:

```bash
<skill_dir>/scripts/nwp fig-typst <fig.typ> <figures/fig>
```

Recommended academic Typst preamble (for `journal_general` / `thesis`) so diagram typography harmonizes with body text:

```typst
#set page(width: 180mm, height: auto, margin: 2mm, fill: white)
#set text(font: ("STIX Two Text", "Noto Serif SC"), size: 8pt, fill: rgb("#18181B"), lang: "zh")
#show math.equation: set text(font: "STIX Two Math", size: 8pt)
#show raw: set text(font: ("IBM Plex Mono", "Noto Serif SC"), size: 7.2pt, fill: rgb("#273444"))
```

- Keep width within ~165–205 mm (`journal_general` wide-bleed figure width is ~166 mm) and inspect the rendered PNG before compiling the document.

## 2. Data Charts & Plots (matplotlib + `nwp_plot`)

Run plotting scripts through `nwp python` (uses the skill `.venv`, sets `MPLCONFIGDIR=/tmp/mpl_cache`, and puts `nwp_plot` on `PYTHONPATH`):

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

`apply_journal_style()` registers local user/system TTF fonts, sets `mathtext.fontset = "stix"`, and sets `svg.fonttype = "path"` (converts glyphs to vector outlines so SVG text renders identically across OSes).
