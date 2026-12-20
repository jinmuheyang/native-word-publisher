#!/usr/bin/env python3
"""Cross-platform path, font directory, and external tool discovery for native-word-publisher."""

from __future__ import annotations

import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent
SKILL_DIR = SCRIPTS_DIR.parent
RESOURCES_DIR = SKILL_DIR / "resources"
THEMES_DIR = RESOURCES_DIR / "themes"
FILTERS_DIR = RESOURCES_DIR / "filters"
EXAMPLES_DIR = SKILL_DIR / "examples"
REFERENCES_DIR = SKILL_DIR / "references"

WORD_APPLESCRIPT = SCRIPTS_DIR / "export_word_silent.applescript"
SEMANTIC_LUA_FILTER = FILTERS_DIR / "semantic_docx.lua"
SKILL_STAGE_DIR = SKILL_DIR / "_word_stage"

IS_MACOS = sys.platform == "darwin"
IS_WINDOWS = sys.platform == "win32"
IS_LINUX = sys.platform.startswith("linux")

OFFICE_TMP_ROOT = Path.home() / "Library/Group Containers/UBF8T346G9.Office/TemporaryItems"


def default_fallback_stage_dir() -> Path:
    """Fallback persistent staging directory used only when SKILL_DIR is read-only."""
    if IS_WINDOWS:
        base = Path(os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData/Local")))
        return base / "native-word-publisher" / "_word_stage"
    return Path.home() / ".native-word-publisher" / "_word_stage"


def get_font_dirs() -> list[Path]:
    """Return existing user and system font directories for the current OS."""
    candidates: list[Path] = []
    if IS_MACOS:
        candidates = [
            Path.home() / "Library/Fonts",
            Path("/Library/Fonts"),
            Path("/System/Library/Fonts/Supplemental"),
        ]
    elif IS_WINDOWS:
        local = Path(os.environ.get("LOCALAPPDATA", ""))
        candidates = [
            local / "Microsoft/Windows/Fonts",
            Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
        ]
    else:
        candidates = [
            Path.home() / ".local/share/fonts",
            Path.home() / ".fonts",
            Path("/usr/local/share/fonts"),
            Path("/usr/share/fonts"),
        ]
    return [p for p in candidates if p.exists()]


def has_macos_word() -> bool:
    """Return True when Microsoft Word.app is installed on macOS."""
    if not IS_MACOS:
        return False
    return Path("/Applications/Microsoft Word.app").exists() or (
        Path.home() / "Applications/Microsoft Word.app"
    ).exists()


def resolve_pdf_engine(requested: str = "auto") -> str:
    """Resolve `auto` to `word` on macOS when Microsoft Word is installed, otherwise `libreoffice`."""
    if requested != "auto":
        return requested
    return "word" if has_macos_word() else "libreoffice"


def find_quarto() -> str | None:
    """Locate the Quarto CLI binary across macOS, Linux, and Windows."""
    for cand in (
        os.environ.get("QUARTO_BIN"),
        shutil.which("quarto"),
        str(Path.home() / ".local/bin/quarto"),
        "/opt/homebrew/bin/quarto",
        "/usr/local/bin/quarto",
    ):
        if cand and Path(cand).exists():
            return cand
    return None


def find_pandoc_cmd() -> list[str]:
    """Return a command prefix invoking Pandoc (standalone or Quarto-bundled)."""
    pandoc_bin = shutil.which("pandoc")
    if pandoc_bin:
        return [pandoc_bin]
    quarto_bin = find_quarto()
    if quarto_bin:
        return [quarto_bin, "pandoc"]
    raise RuntimeError("Neither pandoc nor quarto found on PATH.")


def find_pdftoppm() -> str | None:
    """Locate pdftoppm (poppler) for PDF-to-PNG visual inspection."""
    for cand in (
        shutil.which("pdftoppm"),
        "/opt/homebrew/bin/pdftoppm",
        "/usr/local/bin/pdftoppm",
    ):
        if cand and Path(cand).exists():
            return cand
    return None


def render_pdf_previews(out_pdf: Path, preview_dir: Path, dpi: int = 140) -> list[Path]:
    """Render each page of a PDF to PNG files inside preview_dir."""
    pdftoppm = find_pdftoppm()
    if not pdftoppm:
        raise RuntimeError("pdftoppm not found; install poppler to render page previews.")
    preview_dir.mkdir(parents=True, exist_ok=True)
    for old in preview_dir.glob("page-*.png"):
        old.unlink()
    subprocess.run(
        [pdftoppm, "-png", "-r", str(dpi), str(out_pdf), str(preview_dir / "page")],
        check=True,
    )
    return sorted(preview_dir.glob("page-*.png"))


def find_poppler_tool(name: str) -> str | None:
    """Locate a poppler CLI utility (`pdfinfo`, `pdffonts`, `pdftotext`, `pdftoppm`)."""
    for cand in (
        shutil.which(name),
        f"/opt/homebrew/bin/{name}",
        f"/usr/local/bin/{name}",
    ):
        if cand and Path(cand).exists():
            return cand
    return None


def find_soffice() -> str | None:
    """Locate LibreOffice soffice binary for cross-platform PDF fallback."""
    for cand in (
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if cand and Path(cand).exists():
            return cand
    return None


def rasterize_svg_to_png(svg_path: Path, png_out: Path, width_px: int = 2400) -> None:
    """Rasterize an SVG fallback PNG using the best available cross-platform CLI tool."""
    png_out.parent.mkdir(parents=True, exist_ok=True)
    rsvg = shutil.which("rsvg-convert")
    if rsvg:
        subprocess.run(
            [rsvg, "-w", str(width_px), "-o", str(png_out), str(svg_path)],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        return

    inkscape = shutil.which("inkscape")
    if inkscape:
        subprocess.run(
            [inkscape, str(svg_path), f"--export-filename={png_out}", f"--export-width={width_px}"],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        return

    if IS_MACOS and shutil.which("qlmanage"):
        subprocess.run(
            ["qlmanage", "-t", "-s", str(width_px), "-o", str(png_out.parent), str(svg_path)],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        ql_out = png_out.parent / f"{svg_path.name}.png"
        if ql_out.exists():
            ql_out.replace(png_out)
            return

    raise RuntimeError(
        f"Cannot rasterize {svg_path.name} to PNG: provide a paired .png next to the .svg, "
        "or install rsvg-convert / inkscape (macOS also supports qlmanage)."
    )


DEFAULT_THEME = "business"

THEME_ORDER: list[str] = [
    "business",
    "briefing",
    "gov_official",
    "thesis",
    "tech_spec",
    "journal_general",
]

# Backward-compatible CLI aliases for legacy v3.0 theme names
THEME_ALIASES: dict[str, str] = {
    "journal_pro": "journal_general",
    "journal": "journal_general",
    "oxbridge": "journal_general",
    "academic": "thesis",
    "editorial": "business",
    "modern": "tech_spec",
}


def resolve_theme_name(name: str) -> str:
    """Resolve a theme name or legacy alias to its canonical theme stem."""
    return THEME_ALIASES.get(name, name)


def resolve_theme_path(name: str) -> Path:
    """Resolve a canonical theme name or legacy alias to its JSON path under resources/themes."""
    canonical = resolve_theme_name(name)
    return THEMES_DIR / f"{canonical}.json"


def list_theme_paths() -> list[Path]:
    """Return built-in theme JSON paths ordered by THEME_ORDER (followed by any extra JSONs)."""
    if not THEMES_DIR.exists():
        return []
    rank = {name: idx for idx, name in enumerate(THEME_ORDER)}
    return sorted(THEMES_DIR.glob("*.json"), key=lambda p: (rank.get(p.stem, 999), p.stem))


def list_theme_names(*, include_aliases: bool = False) -> list[str]:
    """Return built-in theme names (optionally appending legacy CLI aliases)."""
    names = [p.stem for p in list_theme_paths()]
    if include_aliases:
        for alias, target in THEME_ALIASES.items():
            if target in names and alias not in names:
                names.append(alias)
    return names


def platform_summary() -> str:
    return f"{platform.system()} {platform.machine()}"
