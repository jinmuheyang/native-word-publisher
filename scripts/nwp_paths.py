#!/usr/bin/env python3
"""Cross-platform path, font directory, and external tool discovery for native-word-publisher."""

from __future__ import annotations

import json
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
        local_env = os.environ.get("LOCALAPPDATA")
        if local_env:
            candidates.append(Path(local_env) / "Microsoft/Windows/Fonts")
        candidates.append(Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts")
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


def _windows_install_roots() -> list[Path]:
    """Return deduplicated common Windows installation root directories from env vars."""
    raw = (
        os.environ.get("ProgramFiles"),
        os.environ.get("ProgramW6432"),
        os.environ.get("ProgramFiles(x86)"),
        os.environ.get("LOCALAPPDATA"),
    )
    roots: list[Path] = []
    seen: set[str] = set()
    for val in raw:
        if not val:
            continue
        key = val.lower()
        if key not in seen:
            seen.add(key)
            roots.append(Path(val))
    return roots


def _windows_scoop_roots() -> list[Path]:
    """Return deduplicated Scoop root directories (env vars, ~/.config/scoop/config.json, PATH shims, default)."""
    raw: list[Path] = []
    for env_key in ("SCOOP", "SCOOP_GLOBAL"):
        val = os.environ.get(env_key)
        if val:
            raw.append(Path(val))
    user_profile = os.environ.get("USERPROFILE")
    if user_profile:
        cfg = Path(user_profile) / ".config/scoop/config.json"
        if cfg.is_file():
            try:
                root_val = json.loads(cfg.read_text(encoding="utf-8")).get("root_path")
                if isinstance(root_val, str) and root_val.strip():
                    raw.append(Path(root_val.strip()))
            except (OSError, ValueError):
                pass
    for entry in os.environ.get("PATH", "").split(os.pathsep):
        if not entry:
            continue
        p = Path(entry.strip().strip('"'))
        if p.name.lower() == "shims" and (p.parent / "apps").is_dir():
            raw.append(p.parent)
    if user_profile:
        raw.append(Path(user_profile) / "scoop")
    roots: list[Path] = []
    seen: set[str] = set()
    for p in raw:
        key = str(p).lower()
        if key not in seen:
            seen.add(key)
            roots.append(p)
    return roots


def _windows_pkg_shim_dirs() -> list[Path]:
    """Return common Windows package-manager shim directories (WinGet, Scoop, Chocolatey)."""
    dirs: list[Path] = []
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        dirs.append(Path(local_app) / "Microsoft/WinGet/Links")
    for scoop_root in _windows_scoop_roots():
        dirs.append(scoop_root / "shims")
    program_data = os.environ.get("ProgramData")
    if program_data:
        dirs.append(Path(program_data) / "chocolatey/bin")
    return dirs


def _first_existing_file(candidates: list[str | Path | None]) -> str | None:
    """Return the first candidate path that exists and is a regular file."""
    for cand in candidates:
        if cand and Path(cand).is_file():
            return str(cand)
    return None


def find_quarto() -> str | None:
    """Locate the Quarto CLI binary across macOS, Linux, and Windows."""
    candidates: list[str | Path | None] = [
        os.environ.get("QUARTO_BIN"),
        shutil.which("quarto"),
    ]
    if IS_WINDOWS:
        for root in _windows_install_roots():
            candidates.append(root / "Quarto/bin/quarto.exe")
            candidates.append(root / "Programs/Quarto/bin/quarto.exe")
        for shim_dir in _windows_pkg_shim_dirs():
            candidates.append(shim_dir / "quarto.exe")
        for scoop_root in _windows_scoop_roots():
            candidates.append(scoop_root / "apps/quarto/current/bin/quarto.exe")
        user_profile = os.environ.get("USERPROFILE")
        if user_profile:
            candidates.append(Path(user_profile) / ".local/bin/quarto.exe")
    else:
        candidates.extend(
            [
                Path.home() / ".local/bin/quarto",
                "/opt/homebrew/bin/quarto",
                "/usr/local/bin/quarto",
            ]
        )
    return _first_existing_file(candidates)


def find_pandoc_cmd() -> list[str]:
    """Return a command prefix invoking Pandoc (standalone or Quarto-bundled)."""
    candidates: list[str | Path | None] = [shutil.which("pandoc")]
    if IS_WINDOWS:
        for root in _windows_install_roots():
            candidates.append(root / "Pandoc/pandoc.exe")
            candidates.append(root / "Programs/Pandoc/pandoc.exe")
        for shim_dir in _windows_pkg_shim_dirs():
            candidates.append(shim_dir / "pandoc.exe")
    pandoc_bin = _first_existing_file(candidates)
    if pandoc_bin:
        return [pandoc_bin]
    quarto_bin = find_quarto()
    if quarto_bin:
        return [quarto_bin, "pandoc"]
    raise RuntimeError(
        "Neither pandoc nor quarto found on PATH or standard install locations. Run `nwp doctor`."
    )


def find_pdftoppm() -> str | None:
    """Locate pdftoppm (poppler) for PDF-to-PNG visual inspection."""
    return find_poppler_tool("pdftoppm")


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
    candidates: list[str | Path | None] = [shutil.which(name)]
    if IS_WINDOWS:
        exe = name if name.lower().endswith(".exe") else f"{name}.exe"
        for shim_dir in _windows_pkg_shim_dirs():
            candidates.append(shim_dir / exe)
        for scoop_root in _windows_scoop_roots():
            candidates.append(scoop_root / "apps/poppler/current/Library/bin" / exe)
            candidates.append(scoop_root / "apps/poppler/current/bin" / exe)
        local_app = os.environ.get("LOCALAPPDATA")
        if local_app:
            winget_pkgs = Path(local_app) / "Microsoft/WinGet/Packages"
            if winget_pkgs.is_dir():
                candidates.extend(sorted(winget_pkgs.glob(f"oschwartz10612.Poppler*/poppler*/Library/bin/{exe}")))
                candidates.extend(sorted(winget_pkgs.glob(f"oschwartz10612.Poppler*/poppler*/bin/{exe}")))
        roots = _windows_install_roots()
        sys_drive = os.environ.get("SystemDrive")
        if sys_drive:
            drive_path = Path(sys_drive if sys_drive.endswith(("\\", "/")) else sys_drive + os.sep)
            roots.append(drive_path)
        for root in roots:
            if not root.is_dir():
                continue
            candidates.append(root / "poppler/Library/bin" / exe)
            candidates.append(root / "poppler/bin" / exe)
            candidates.extend(sorted(root.glob(f"poppler*/Library/bin/{exe}")))
            candidates.extend(sorted(root.glob(f"poppler*/bin/{exe}")))
    else:
        candidates.extend(
            [
                f"/opt/homebrew/bin/{name}",
                f"/usr/local/bin/{name}",
            ]
        )
    return _first_existing_file(candidates)


def find_soffice() -> str | None:
    """Locate LibreOffice soffice binary for cross-platform PDF fallback."""
    candidates: list[str | Path | None] = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
    ]
    if IS_WINDOWS:
        for root in _windows_install_roots():
            candidates.append(root / "LibreOffice/program/soffice.exe")
            candidates.append(root / "Programs/LibreOffice/program/soffice.exe")
        for shim_dir in _windows_pkg_shim_dirs():
            candidates.append(shim_dir / "soffice.exe")
        for scoop_root in _windows_scoop_roots():
            candidates.append(scoop_root / "apps/libreoffice/current/LibreOffice/program/soffice.exe")
            candidates.append(scoop_root / "apps/libreoffice/current/program/soffice.exe")
            candidates.append(
                scoop_root / "apps/libreoffice-portable/current/App/libreoffice/program/soffice.exe"
            )
    else:
        candidates.extend(
            [
                "/opt/homebrew/bin/soffice",
                "/usr/local/bin/soffice",
                "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            ]
        )
    return _first_existing_file(candidates)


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
    return sorted(
        (p for p in THEMES_DIR.glob("*.json") if not p.name.startswith("._")),
        key=lambda p: (rank.get(p.stem, 999), p.stem),
    )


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
