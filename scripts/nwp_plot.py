#!/usr/bin/env python3
"""Reusable matplotlib styling and dual-track SVG + 300 DPI PNG export helpers for publication figures."""

from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager

from nwp_paths import get_font_dirs

JOURNAL_PALETTE = {
    "ink": "#18181B",
    "slate": "#1F2937",
    "prussian": "#2B4C7E",
    "sage": "#3E6259",
    "ochre": "#A16207",
    "burgundy": "#7C2D12",
    "muted": "#5C6470",
    "grid": "#E5E7EB",
}


def register_local_publication_fonts() -> int:
    """Register user and system TrueType fonts across macOS, Linux, and Windows."""
    loaded = 0
    for font_dir in get_font_dirs():
        patterns = ("*.ttf", "*.otf") if "Supplemental" not in str(font_dir) else ("STIXTwo*.ttf",)
        for pat in patterns:
            for font_path in font_dir.glob(pat):
                try:
                    font_manager.fontManager.addfont(str(font_path))
                    loaded += 1
                except Exception:
                    continue
    return loaded


PREFERRED_FONT_FAMILIES: tuple[str, ...] = (
    "STIX Two Text",
    "Noto Serif SC",
    "Songti SC",
    "SimSun",
    "Microsoft YaHei",
    "DejaVu Sans",
)


def resolve_font_fallback_chain() -> list[str]:
    """Return preferred publication fonts installed on this machine, avoiding matplotlib findfont spam."""
    installed = {entry.name for entry in font_manager.fontManager.ttflist}
    available = [name for name in PREFERRED_FONT_FAMILIES if name in installed]
    return available if available else list(PREFERRED_FONT_FAMILIES)


def apply_journal_style(font_size: float = 9.0) -> None:
    """Apply harmonized publication typography and cross-OS outlined SVG settings."""
    register_local_publication_fonts()
    plt.rcParams.update(
        {
            "font.family": resolve_font_fallback_chain(),
            "font.size": font_size,
            "mathtext.fontset": "stix",
            "svg.fonttype": "path",
            "axes.unicode_minus": False,
            "axes.edgecolor": "#4B5563",
            "axes.linewidth": 0.75,
            "axes.spines.top": False,
            "axes.spines.right": False,
            "grid.color": "#E5E7EB",
            "grid.linewidth": 0.6,
            "savefig.facecolor": "white",
        }
    )


def save_dual_track(fig: plt.Figure, out_stem: str | Path, dpi: int = 300) -> tuple[Path, Path]:
    """Save paired `<stem>.svg` (outlined vector) and `<stem>.png` (300 DPI fallback)."""
    stem = Path(out_stem)
    stem.parent.mkdir(parents=True, exist_ok=True)
    svg_path = stem.with_suffix(".svg")
    png_path = stem.with_suffix(".png")
    fig.savefig(svg_path, bbox_inches="tight")
    fig.savefig(png_path, dpi=dpi, bbox_inches="tight")
    return svg_path, png_path
