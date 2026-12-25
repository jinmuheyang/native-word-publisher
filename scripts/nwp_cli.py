#!/usr/bin/env python3
"""Unified CLI entrypoint for native-word-publisher (`scripts/nwp`)."""

from __future__ import annotations

import argparse
import importlib.util
import json
import os
import subprocess
import sys
from pathlib import Path

from build_doc import _maybe_export_and_preview, main as build_doc_main
from doc_inspect import main as inspect_main
from doc_patch import main as patch_main
from form_filler import fill_blank_form
from nwp_paths import (
    DEFAULT_THEME,
    SCRIPTS_DIR,
    SEMANTIC_LUA_FILTER,
    SKILL_DIR,
    THEME_ALIASES,
    THEMES_DIR,
    WORD_APPLESCRIPT,
    find_pandoc_cmd,
    find_pdftoppm,
    find_poppler_tool,
    find_quarto,
    find_soffice,
    get_font_dirs,
    has_macos_word,
    list_theme_paths,
    platform_summary,
    render_pdf_previews,
    resolve_pdf_engine,
)
from ooxml_utils import sanitize_docx_file
from shell_assembler import fill_template
from template_analyzer import main as analyze_main
from template_extractor import main as extract_template_main
from verify_docx import main as verify_main
from word_export import export_via_word_silent, resolve_stage_dir_readonly


def _cmd_build(argv: list[str]) -> int:
    build_doc_main(argv)
    return 0


def _cmd_fill(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(
        prog="nwp fill",
        description="Render a fixed Jinja2 .docx template (docxtpl) from a JSON data file.",
    )
    ap.add_argument("--template", "--template-docx", dest="template_docx", type=Path, required=True)
    ap.add_argument("--data", "--data-json", dest="data_json", type=Path, required=True)
    ap.add_argument("--out", type=Path, required=True)
    ap.add_argument("--pdf", type=Path, default=None)
    ap.add_argument("--embed-fonts", action="store_true")
    ap.add_argument("--pdf-engine", choices=["auto", "word", "libreoffice"], default="auto")
    ap.add_argument("--preview-dir", type=Path, default=None)
    ap.add_argument("--stage-dir", type=Path, default=None)
    args = ap.parse_args(argv)

    out_docx = args.out.resolve()
    fill_template(args.template_docx.resolve(), args.data_json.resolve(), out_docx)
    print(f"[OK] Filled docxtpl template: {out_docx}")
    _maybe_export_and_preview(
        out_docx=out_docx,
        out_pdf=args.pdf.resolve() if args.pdf else None,
        embed_fonts=args.embed_fonts,
        pdf_engine=args.pdf_engine,
        preview_dir=args.preview_dir.resolve() if args.preview_dir else None,
        stage_dir=args.stage_dir.resolve() if args.stage_dir else None,
    )
    return 0


def _cmd_fill_form(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(
        prog="nwp fill-form",
        description="Fill a blank institutional .docx form (without Jinja2 tags) by detected slot ID or label.",
    )
    ap.add_argument("form_docx", type=Path, help="Blank .docx form path.")
    ap.add_argument("--data", "--data-json", dest="data_json", type=Path, required=True)
    ap.add_argument("--out", type=Path, required=True)
    ap.add_argument("--pdf", type=Path, default=None)
    ap.add_argument("--embed-fonts", action="store_true")
    ap.add_argument("--pdf-engine", choices=["auto", "word", "libreoffice"], default="auto")
    ap.add_argument("--preview-dir", type=Path, default=None)
    ap.add_argument("--stage-dir", type=Path, default=None)
    ap.add_argument("--json", action="store_true", dest="as_json")
    args = ap.parse_args(argv)

    spec = json.loads(args.data_json.read_text(encoding="utf-8"))
    out_docx = args.out.resolve()
    res = fill_blank_form(args.form_docx.resolve(), spec, out_docx)
    if args.as_json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(
            f"[OK] Filled blank form: {res['out_docx']} "
            f"(slots={res['filled_slots']}, checkboxes={res['checkboxes_updated']})"
        )
        if res["unmatched_keys"]:
            print(f"[WARN] Unmatched keys: {res['unmatched_keys']}")
    _maybe_export_and_preview(
        out_docx=out_docx,
        out_pdf=args.pdf.resolve() if args.pdf else None,
        embed_fonts=args.embed_fonts,
        pdf_engine=args.pdf_engine,
        preview_dir=args.preview_dir.resolve() if args.preview_dir else None,
        stage_dir=args.stage_dir.resolve() if args.stage_dir else None,
    )
    return 0


def _cmd_sanitize(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(
        prog="nwp sanitize",
        description="Repair missing [Content_Types].xml entries, OOXML child ordering, drawing IDs, and Word prompt flags.",
    )
    ap.add_argument("in_docx", type=Path, help="Input .docx file.")
    ap.add_argument("--out", type=Path, default=None, help="Output .docx path (default: repair in-place).")
    ap.add_argument("--json", action="store_true", dest="as_json")
    args = ap.parse_args(argv)

    src = args.in_docx.resolve()
    dst = args.out.resolve() if args.out else src
    report = sanitize_docx_file(src, dst, strip_update_prompts=True)
    if args.as_json:
        print(json.dumps({"docx": str(dst), **report}, ensure_ascii=False, indent=2))
    else:
        print(f"[OK] Sanitized {dst} (healed={report['healed_total']})")
        if report["healed_total"]:
            for k, v in report.items():
                if k != "healed_total" and v:
                    print(f"  {k}: {v}")
    return 0


def _cmd_export(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(
        prog="nwp export",
        description="Export .docx to PDF via Microsoft Word (macOS) or LibreOffice, with optional TrueType font embedding.",
    )
    ap.add_argument("in_docx", type=Path, help="Input .docx file.")
    ap.add_argument("--pdf", type=Path, default=None, help="Output PDF path.")
    ap.add_argument("--embed-fonts", action="store_true", help="Embed subsetted TrueType fonts via MS Word (macOS).")
    ap.add_argument("--out-docx", type=Path, default=None, help="Write font-embedded .docx to a new path.")
    ap.add_argument("--pdf-engine", choices=["auto", "word", "libreoffice"], default="auto")
    ap.add_argument("--preview-dir", type=Path, default=None, help="Render PDF pages to PNG previews.")
    ap.add_argument("--stage-dir", type=Path, default=None, help="Override Word staging directory.")
    args = ap.parse_args(argv)

    if args.pdf is None and not args.embed_fonts:
        ap.error("Specify at least one of --pdf or --embed-fonts")

    in_docx = args.in_docx.resolve()
    out_pdf = args.pdf.resolve() if args.pdf else None
    stage_dir = args.stage_dir.resolve() if args.stage_dir else None
    engine = resolve_pdf_engine(args.pdf_engine)

    if engine == "libreoffice":
        if args.embed_fonts:
            ap.error("--embed-fonts requires --pdf-engine word (Microsoft Word on macOS)")
        _maybe_export_and_preview(
            out_docx=in_docx,
            out_pdf=out_pdf,
            embed_fonts=False,
            pdf_engine="libreoffice",
            preview_dir=args.preview_dir.resolve() if args.preview_dir else None,
            stage_dir=stage_dir,
        )
        return 0

    emb_target = (args.out_docx or in_docx).resolve() if args.embed_fonts else None
    res = export_via_word_silent(
        in_docx=in_docx,
        out_pdf=out_pdf,
        embed_fonts_out_docx=emb_target,
        stage_root=stage_dir,
    )
    print(f"[OK] Silent Word export: {res}")
    if args.preview_dir is not None and out_pdf is not None and out_pdf.exists():
        pages = render_pdf_previews(out_pdf, args.preview_dir.resolve())
        print(f"[OK] Rendered {len(pages)} preview page(s) in: {args.preview_dir.resolve()}")
    return 0


def _cmd_fig_typst(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(
        prog="nwp fig-typst",
        description="Compile a Typst diagram into paired <out-stem>.svg + 300 DPI <out-stem>.png.",
    )
    ap.add_argument("input_typ", type=Path, help="Input .typ file.")
    ap.add_argument("out_stem", type=Path, help="Output path stem without extension (e.g. figures/arch).")
    ap.add_argument("--ppi", type=int, default=300, help="PNG resolution (default: 300).")
    ap.add_argument("--font-path", type=Path, action="append", default=[], help="Extra font search path(s).")
    args = ap.parse_args(argv)

    quarto = find_quarto()
    if not quarto:
        raise RuntimeError("Quarto CLI (with bundled Typst) not found.")

    in_typ = args.input_typ.resolve()
    out_stem = args.out_stem.resolve()
    if out_stem.suffix.lower() in (".svg", ".png"):
        out_stem = out_stem.with_suffix("")
    out_stem.parent.mkdir(parents=True, exist_ok=True)

    font_paths = [*get_font_dirs(), *args.font_path]
    font_flags: list[str] = []
    for fp in font_paths:
        if fp.exists():
            font_flags.extend(["--font-path", str(fp)])

    svg_out = out_stem.with_suffix(".svg")
    png_out = out_stem.with_suffix(".png")
    for fmt, target, extra in (
        ("svg", svg_out, []),
        ("png", png_out, ["--ppi", str(args.ppi)]),
    ):
        subprocess.run(
            [quarto, "typst", "compile", *font_flags, "--format", fmt, *extra, str(in_typ), str(target)],
            check=True,
        )

    print("[OK] Dual-track Typst figure:")
    print(f"  SVG: {svg_out} ({svg_out.stat().st_size // 1024} KB)")
    print(f"  PNG: {png_out} ({png_out.stat().st_size // 1024} KB)")
    return 0


def _cmd_themes(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(prog="nwp themes", description="List built-in document themes from resources/themes.")
    ap.add_argument("--json", action="store_true", dest="as_json")
    args = ap.parse_args(argv)

    rows = []
    aliases_by_target: dict[str, list[str]] = {}
    for alias, target in THEME_ALIASES.items():
        aliases_by_target.setdefault(target, []).append(alias)

    for path in list_theme_paths():
        data = json.loads(path.read_text(encoding="utf-8"))
        fonts = data.get("fonts", {})
        typo = data.get("typography", {})
        rows.append(
            {
                "name": path.stem,
                "display_name": data.get("display_name", ""),
                "scenario": data.get("scenario", ""),
                "indent_chars": typo.get("first_line_chars", 0) // 100,
                "cjk_body": fonts.get("cjk_body", ""),
                "latin_body": fonts.get("latin_body", ""),
                "math": fonts.get("math", ""),
                "description": data.get("description", ""),
                "legacy_aliases": aliases_by_target.get(path.stem, []),
                "path": str(path),
            }
        )

    if args.as_json:
        print(json.dumps(rows, ensure_ascii=False, indent=2))
    else:
        for r in rows:
            default_mark = " (default)" if r["name"] == DEFAULT_THEME else ""
            print(f"- {r['name']}{default_mark}: {r['display_name']}")
            if r["scenario"]:
                print(f"    scenarios: {r['scenario']}")
            print(
                f"    fonts: {r['cjk_body']} / {r['latin_body']} / {r['math']} | "
                f"indent: {r['indent_chars']}ch"
            )
        print("\nLegacy CLI aliases (still accepted by `--theme`): " + ", ".join(f"{k}->{v}" for k, v in THEME_ALIASES.items()))
    return 0


def _scan_installed_fonts() -> dict[str, bool]:
    font_dirs = get_font_dirs()

    def has_glob(pattern: str) -> bool:
        return any(any(d.glob(pattern)) for d in font_dirs)

    return {
        "Noto Serif SC": has_glob("NotoSerifSC*.ttf") or has_glob("NotoSerifCJK*"),
        "LXGW WenKai GB": has_glob("LXGWWenKai*.ttf"),
        "IBM Plex Mono": has_glob("IBMPlexMono*.ttf"),
        "STIX Two Text/Math": has_glob("STIXTwo*.ttf") or has_glob("STIXTwo*.otf"),
    }


def _cmd_doctor(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(prog="nwp doctor", description="Inspect local toolchain, packages, fonts, and staging state.")
    ap.add_argument("--json", action="store_true", dest="as_json")
    args = ap.parse_args(argv)

    pkgs = {}
    for mod in ("docxtpl", "docx", "lxml", "matplotlib", "PIL", "fontTools"):
        pkgs[mod] = importlib.util.find_spec(mod) is not None

    quarto = find_quarto()
    try:
        pandoc = " ".join(find_pandoc_cmd())
    except RuntimeError:
        pandoc = None
    pdftoppm = find_pdftoppm()
    pdfinfo = find_poppler_tool("pdfinfo")
    pdffonts = find_poppler_tool("pdffonts")
    soffice = find_soffice()
    stage_dir, stage_mode = resolve_stage_dir_readonly()
    font_checks = _scan_installed_fonts()

    info = {
        "platform": platform_summary(),
        "skill_dir": str(SKILL_DIR),
        "python": sys.executable,
        "python_version": sys.version.split()[0],
        "packages": pkgs,
        "tools": {
            "quarto": quarto,
            "pandoc": pandoc,
            "ms_word_macos": has_macos_word(),
            "default_pdf_engine": resolve_pdf_engine("auto"),
            "pdftoppm": pdftoppm,
            "pdfinfo": pdfinfo,
            "pdffonts": pdffonts,
            "soffice": soffice,
        },
        "resources": {
            "themes_dir": str(THEMES_DIR),
            "theme_count": len(list_theme_paths()),
            "semantic_lua": SEMANTIC_LUA_FILTER.exists(),
            "word_applescript": WORD_APPLESCRIPT.exists(),
        },
        "word_stage": {
            "dir": str(stage_dir) if stage_dir else None,
            "mode": stage_mode,
        },
        "fonts": font_checks,
    }

    if args.as_json:
        print(json.dumps(info, ensure_ascii=False, indent=2))
    else:
        print(f"Platform   : {info['platform']} (default PDF engine: {info['tools']['default_pdf_engine']})")
        print(f"Skill dir  : {info['skill_dir']}")
        print(f"Python     : {info['python']} ({info['python_version']})")
        print("Packages   : " + ", ".join(f"{k}={'ok' if v else 'MISSING'}" for k, v in pkgs.items()))
        print(
            f"Tools      : quarto={quarto or 'MISSING'} | pandoc={pandoc or 'MISSING'} | "
            f"pdftoppm={pdftoppm or 'MISSING'} | soffice={soffice or 'MISSING'}"
        )
        print(
            f"Resources  : themes={info['resources']['theme_count']} | "
            f"lua={info['resources']['semantic_lua']} | applescript={info['resources']['word_applescript']}"
        )
        print(f"Word stage : {info['word_stage']['dir']} ({info['word_stage']['mode']})")
        print("Fonts      : " + ", ".join(f"{k}={'ok' if v else 'MISSING'}" for k, v in font_checks.items()))

    core_ok = bool(pandoc) and info["resources"]["semantic_lua"] and info["resources"]["theme_count"] > 0
    return 0 if core_ok else 1


def _print_help() -> None:
    print(
        "Usage: nwp <subcommand> [args...]\n\n"
        "Subcommands:\n"
        "  setup             Bootstrap isolated .venv from pyproject.toml\n"
        "  analyze           Auto-classify user .docx/.dotx/.pdf template & extract Style DNA / slots\n"
        "  extract-template  Extract reusable template pack (styles/headers/logos/front-matter) from .docx/.dotx\n"
        "  build             Compile Markdown/Quarto to .docx (themes, --style-override/--set, or --from-template)\n"
        "  inspect           Dump structural outline, styles, tables, and image sizes of an existing .docx\n"
        "  patch             Apply surgical OOXML layout/text/table/image edits to an existing .docx\n"
        "  fill              Fill a Jinja2-tagged .docx template via docxtpl\n"
        "  fill-form         Fill a blank institutional .docx form (no Jinja2 tags) by slot ID or label\n"
        "  export            Export .docx to PDF (macOS MS Word or LibreOffice) & embed fonts\n"
        "  sanitize          Repair OPC ContentTypes, OOXML schema ordering, drawing IDs, and prompt triggers\n"
        "  verify            Check .docx package integrity and optionally render PDF page previews\n"
        "  fig-typst         Compile a Typst .typ diagram to paired .svg + 300 DPI .png\n"
        "  python            Run a Python script inside the skill's .venv (with nwp_plot helper)\n"
        "  themes            List built-in themes from resources/themes\n"
        "  doctor            Check local toolchain, packages, fonts, and Word staging directory\n\n"
        "Run `nwp <subcommand> --help` for subcommand options."
    )


def _cmd_python(argv: list[str]) -> int:
    env = dict(os.environ)
    scripts_str = str(SCRIPTS_DIR)
    existing = env.get("PYTHONPATH", "")
    env["PYTHONPATH"] = f"{scripts_str}{os.pathsep}{existing}" if existing else scripts_str
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    return subprocess.run([sys.executable, "-B", *argv], env=env).returncode


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if not args or args[0] in ("-h", "--help", "help"):
        _print_help()
        return 0

    sub, rest = args[0], args[1:]
    dispatch = {
        "analyze": analyze_main,
        "extract-template": extract_template_main,
        "build": _cmd_build,
        "inspect": inspect_main,
        "patch": patch_main,
        "fill": _cmd_fill,
        "fill-form": _cmd_fill_form,
        "export": _cmd_export,
        "sanitize": _cmd_sanitize,
        "verify": verify_main,
        "fig-typst": _cmd_fig_typst,
        "python": _cmd_python,
        "themes": _cmd_themes,
        "doctor": _cmd_doctor,
    }
    handler = dispatch.get(sub)
    if handler is None:
        print(f"Unknown subcommand: {sub}\n", file=sys.stderr)
        _print_help()
        return 2
    return int(handler(rest) or 0)


if __name__ == "__main__":
    sys.exit(main())
