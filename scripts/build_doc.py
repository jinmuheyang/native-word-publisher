#!/usr/bin/env python3
"""Cross-platform Native Word (.docx) Publishing Pipeline."""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import zlib
from pathlib import Path
from typing import Any, Dict, List, Tuple
from urllib.parse import unquote, urlparse
from urllib.request import url2pathname

from build_reference import build_reference_docx
from nwp_paths import (
    DEFAULT_THEME,
    SEMANTIC_LUA_FILTER,
    THEMES_DIR,
    find_pandoc_cmd,
    find_pdftoppm,
    find_quarto,
    find_soffice,
    list_theme_names,
    rasterize_svg_to_png,
    render_pdf_previews,
    resolve_pdf_engine,
    resolve_theme_name,
    resolve_theme_path,
)
from polish_docx import polish_docx
from shell_assembler import fill_template, prepend_cover_and_toc
from style_spec import apply_style_overrides, parse_set_assignments
from svg_embed import embed_svg_blips
from template_extractor import (
    allocate_unique_style_id,
    apply_overrides_to_reference_docx,
    ensure_normal_indented_body_style,
    extract_template_pack,
    splice_frontmatter_from_template,
    strip_markdown_heading_numbers,
)
from word_export import export_via_word_silent

PANDOC_MD_FROM = "markdown+pipe_tables+table_captions+tex_math_dollars+raw_html"


def _walk_pandoc_images(node: Any, out: list[str]) -> None:
    """Collect Image destination strings in exact Pandoc AST document order."""
    if isinstance(node, list):
        for item in node:
            _walk_pandoc_images(item, out)
    elif isinstance(node, dict):
        if node.get("t") == "Image":
            c = node.get("c")
            if isinstance(c, list) and len(c) >= 3 and isinstance(c[2], list) and c[2]:
                out.append(str(c[2][0]))
                return
        for v in node.values():
            _walk_pandoc_images(v, out)


def _extract_pandoc_image_sources(md_path: Path) -> list[str]:
    """Use Pandoc's own Markdown parser across both metadata and body blocks."""
    out = subprocess.check_output(
        [*find_pandoc_cmd(), str(md_path), f"--from={PANDOC_MD_FROM}", "--to=json"],
        text=True,
        encoding="utf-8",
    )
    ast = json.loads(out)
    sources: list[str] = []
    _walk_pandoc_images(ast.get("meta", {}), sources)
    _walk_pandoc_images(ast.get("blocks", []), sources)
    return sources


def _resolve_local_image_path(raw_src: str, base_dir: Path) -> Path | None:
    """Resolve a Markdown image destination to a local filesystem Path (returns None for remote/data URIs)."""
    parsed = urlparse(raw_src)
    scheme = parsed.scheme.lower()
    if scheme in ("http", "https", "data"):
        return None
    if scheme == "file":
        local_path = url2pathname(parsed.path)
        if parsed.netloc and parsed.netloc.lower() != "localhost":
            local_path = f"//{parsed.netloc}{local_path}"
        return Path(local_path).resolve()

    cand_raw = Path(raw_src)
    abs_p = cand_raw if cand_raw.is_absolute() else (base_dir / cand_raw).resolve()
    if abs_p.exists():
        return abs_p
    cand_unq = Path(unquote(raw_src))
    alt_p = cand_unq if cand_unq.is_absolute() else (base_dir / cand_unq).resolve()
    return alt_p if alt_p.exists() else abs_p


def _stamp_opaque_fallback_token(staged_img: Path, token: str) -> bytes:
    """Inject an opaque non-path metadata marker into a staged PNG/JPEG fallback so vector assets never collide with raster-only or other SVG fallbacks."""
    raw = staged_img.read_bytes()
    payload = token.encode("ascii")
    ext = staged_img.suffix.lower()
    if ext == ".png" and raw.startswith(b"\x89PNG\r\n\x1a\n") and len(raw) >= 12 and raw[-8:-4] == b"IEND":
        data = b"nwp_asset\x00" + payload
        chunk = struct.pack(">I", len(data)) + b"tEXt" + data + struct.pack(">I", zlib.crc32(b"tEXt" + data) & 0xFFFFFFFF)
        stamped = raw[:-12] + chunk + raw[-12:]
        staged_img.write_bytes(stamped)
        return stamped
    if ext in (".jpg", ".jpeg") and raw.startswith(b"\xFF\xD8"):
        seg_data = b"nwp_asset:" + payload
        com = b"\xFF\xFE" + struct.pack(">H", len(seg_data) + 2) + seg_data
        stamped = raw[:2] + com + raw[2:]
        staged_img.write_bytes(stamped)
        return stamped
    return raw


def _register_svg_hash(
    staged_img: Path,
    svg_path: Path,
    svg_by_sha256: Dict[str, Path],
    asset_seq: int,
) -> None:
    """Assign every vector-backed fallback a unique opaque metadata token and map its SHA-256 -> SVG path."""
    stamped = _stamp_opaque_fallback_token(staged_img, f"nwp-vec-{asset_seq}")
    digest = hashlib.sha256(stamped).hexdigest()
    svg_by_sha256[digest] = svg_path.resolve()


def _prepare_dual_track_markdown(
    input_md: Path, tmp_dir: Path
) -> Tuple[Path, Dict[str, Path], Path]:
    """Parse real Markdown image nodes via Pandoc AST, validate local files, and map fallback SHA-256 -> SVG."""
    staged_md = tmp_dir / f"staged{input_md.suffix or '.md'}"
    staged_md.write_text(input_md.read_text(encoding="utf-8"), encoding="utf-8")

    base_dir = input_md.parent
    media_dir = tmp_dir / "_media"
    media_dir.mkdir(parents=True, exist_ok=True)

    sources = _extract_pandoc_image_sources(staged_md)
    svg_by_sha256: Dict[str, Path] = {}
    rewrite_map: dict[str, str] = {}
    img_counter = 0

    for raw_src in sources:
        abs_p = _resolve_local_image_path(raw_src, base_dir)
        if abs_p is None:
            continue

        if not abs_p.exists():
            disp = unquote(raw_src)
            raise FileNotFoundError(
                f"Referenced local image not found in {input_md.name}: {disp!r} (resolved: {abs_p})"
            )

        ext = abs_p.suffix.lower()
        if ext == ".svg":
            if raw_src not in rewrite_map:
                img_counter += 1
                local_png = media_dir / f"img_{img_counter}.png"
                png_sib = abs_p.with_suffix(".png")
                if png_sib.exists():
                    shutil.copy2(png_sib, local_png)
                else:
                    rasterize_svg_to_png(abs_p, local_png, width_px=2400)
                _register_svg_hash(local_png, abs_p, svg_by_sha256, img_counter)
                rewrite_map[raw_src] = str(local_png)
        elif ext in (".png", ".jpg", ".jpeg"):
            if raw_src not in rewrite_map:
                img_counter += 1
                local_img = media_dir / f"img_{img_counter}{ext}"
                shutil.copy2(abs_p, local_img)
                svg_sib = abs_p.with_suffix(".svg")
                if svg_sib.exists():
                    _register_svg_hash(local_img, svg_sib, svg_by_sha256, img_counter)
                rewrite_map[raw_src] = str(local_img)

    rewrite_json = tmp_dir / "_image_rewrite.json"
    rewrite_json.write_text(json.dumps(rewrite_map, ensure_ascii=False, indent=2), encoding="utf-8")
    return staged_md, svg_by_sha256, rewrite_json


def _compile_with_quarto(
    staged_md: Path,
    ref_docx: Path,
    lua_filter: Path,
    raw_docx: Path,
    resource_dir: Path,
    bibliography: Path | None = None,
    csl: Path | None = None,
    image_rewrite_json: Path | None = None,
) -> None:
    quarto_bin = find_quarto()
    if not quarto_bin:
        raise RuntimeError("Quarto CLI not found. Install Quarto or pass --compiler pandoc.")

    qmd_src = staged_md.with_suffix(".qmd")
    body_text = staged_md.read_text(encoding="utf-8")

    meta_cfg: dict = {
        "format": {
            "docx": {
                "reference-doc": str(ref_docx),
                "fig-align": "center",
            }
        },
        "filters": [str(lua_filter)],
    }
    if not body_text.lstrip().startswith("---"):
        meta_cfg["from"] = "markdown+pipe_tables+table_captions+tex_math_dollars+raw_html"
    if bibliography and bibliography.exists():
        meta_cfg["bibliography"] = str(bibliography)
    if csl and csl.exists():
        meta_cfg["csl"] = str(csl)

    meta_file = staged_md.parent / "_pipeline_meta.json"
    meta_file.write_text(json.dumps(meta_cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    qmd_src.write_text(body_text, encoding="utf-8")

    cmd = [
        quarto_bin,
        "render",
        qmd_src.name,
        "--to",
        "docx",
        "--output",
        raw_docx.name,
        "--metadata-file",
        str(meta_file),
    ]
    env = dict(os.environ)
    env["QUARTO_PYTHON"] = sys.executable
    if image_rewrite_json is not None:
        env["NWP_IMAGE_REWRITE_JSON"] = str(image_rewrite_json)
    subprocess.run(cmd, check=True, cwd=str(qmd_src.parent), env=env)
    emitted = qmd_src.parent / raw_docx.name
    if emitted != raw_docx and emitted.exists():
        shutil.copy2(emitted, raw_docx)
    elif not raw_docx.exists():
        alt = qmd_src.parent / f"{qmd_src.stem}.docx"
        if alt.exists():
            shutil.copy2(alt, raw_docx)


def _compile_with_pandoc(
    staged_md: Path,
    ref_docx: Path,
    lua_filter: Path,
    raw_docx: Path,
    resource_dir: Path,
    bibliography: Path | None = None,
    csl: Path | None = None,
    image_rewrite_json: Path | None = None,
) -> None:
    path_sep = ";" if sys.platform == "win32" else ":"
    cmd = [
        *find_pandoc_cmd(),
        str(staged_md),
        f"--from={PANDOC_MD_FROM}",
        "--to=docx",
        f"--reference-doc={ref_docx}",
        f"--lua-filter={lua_filter}",
        f"--resource-path={resource_dir}{path_sep}{staged_md.parent}",
        "-o",
        str(raw_docx),
    ]
    if bibliography and bibliography.exists():
        cmd.extend(["--citeproc", f"--bibliography={bibliography}"])
        if csl and csl.exists():
            cmd.append(f"--csl={csl}")
    env = dict(os.environ)
    if image_rewrite_json is not None:
        env["NWP_IMAGE_REWRITE_JSON"] = str(image_rewrite_json)
    subprocess.run(cmd, check=True, env=env)


def _export_pdf_libreoffice(in_docx: Path, out_pdf: Path) -> None:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError(
            "LibreOffice (soffice) not found on PATH or standard install locations. "
            "Install LibreOffice or run `nwp doctor`."
        )
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as lo_tmp:
        profile_uri = Path(lo_tmp).resolve().as_uri()
        subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={profile_uri}",
                "--headless",
                "--nologo",
                "--nofirststartwizard",
                "--convert-to",
                "pdf",
                "--outdir",
                str(out_pdf.parent),
                str(in_docx),
            ],
            check=True,
        )
    generated = out_pdf.parent / (in_docx.stem + ".pdf")
    if generated != out_pdf and generated.exists():
        generated.replace(out_pdf)


def _maybe_export_and_preview(
    out_docx: Path,
    out_pdf: Path | None,
    embed_fonts: bool,
    pdf_engine: str,
    preview_dir: Path | None,
    stage_dir: Path | None = None,
) -> None:
    if out_pdf is not None or embed_fonts:
        engine = resolve_pdf_engine(pdf_engine)
        if engine == "word":
            res = export_via_word_silent(
                in_docx=out_docx,
                out_pdf=out_pdf,
                embed_fonts_out_docx=out_docx if embed_fonts else None,
                stage_root=stage_dir,
            )
            print(f"[OK] Silent Word export: {res}")
        else:
            if embed_fonts:
                raise RuntimeError("--embed-fonts requires --pdf-engine word (Microsoft Word on macOS).")
            if out_pdf is not None:
                _export_pdf_libreoffice(out_docx, out_pdf)
                print(f"[OK] PDF exported (libreoffice): {out_pdf}")

    if preview_dir is not None and out_pdf is not None and out_pdf.exists():
        pages = render_pdf_previews(out_pdf, preview_dir)
        print(f"[OK] Rendered {len(pages)} preview page(s) in: {preview_dir}")


def build_document(
    input_md: Path,
    theme_name: str,
    out_docx: Path,
    out_pdf: Path | None = None,
    preview_dir: Path | None = None,
    compiler: str = "auto",
    embed_fonts: bool = False,
    cover_json: Path | None = None,
    include_toc: bool = True,
    bibliography: Path | None = None,
    csl: Path | None = None,
    pdf_engine: str = "auto",
    theme_json: Path | None = None,
    subtitle: str | None = None,
    kicker: str | None = None,
    header_left: str | None = None,
    header_right: str | None = None,
    no_indent: bool = False,
    stage_dir: Path | None = None,
    style_override: Path | None = None,
    set_overrides: list[str] | None = None,
    from_template: Path | None = None,
    polish_mode: str = "auto",
    keep_frontmatter: bool = False,
    frontmatter_map: Path | None = None,
    strip_md_heading_nums: bool = False,
) -> None:
    raw_override_dict: dict = {}
    if style_override is not None:
        raw_override_dict.update(json.loads(style_override.read_text(encoding="utf-8")))
    if set_overrides:
        from style_spec import _deep_merge_raw

        _deep_merge_raw(raw_override_dict, parse_set_assignments(set_overrides))

    resolved_compiler = compiler
    if resolved_compiler == "auto":
        resolved_compiler = "quarto" if find_quarto() else "pandoc"

    out_docx.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        raw_docx = tmp / "raw.docx"
        tpl_profile: dict | None = None

        if from_template is not None:
            if from_template.is_dir() and (from_template / "template_profile.json").exists():
                tpl_profile = json.loads((from_template / "template_profile.json").read_text(encoding="utf-8"))
                ref_docx = tmp / "reference_from_template.docx"
                shutil.copy2(Path(tpl_profile["reference_docx"]), ref_docx)
            else:
                pack_dir = tmp / "tpl_pack"
                tpl_profile = extract_template_pack(from_template, pack_dir)
                ref_docx = Path(tpl_profile["reference_docx"])

            theme = json.loads(Path(tpl_profile["derived_theme_json"]).read_text(encoding="utf-8"))
            if raw_override_dict:
                apply_overrides_to_reference_docx(
                    ref_docx, raw_override_dict, theme, tpl_profile.get("style_map", {})
                )
                theme = apply_style_overrides(theme, raw_override_dict)
            eff_polish_mode = "template-strict" if polish_mode == "auto" else polish_mode
            style_remap = dict(tpl_profile.get("pandoc_style_remap") or {}) or None
            nwp_normal_body_sid: str | None = None
            if (
                tpl_profile.get("style_map", {}).get("body") == "Normal"
                and isinstance(raw_override_dict.get("body"), dict)
                and any(k in raw_override_dict["body"] for k in ("first_line_chars", "first_line_indent"))
            ):
                # Allocate an unused Normal-based delta style ID without overwriting any existing template style
                nwp_normal_body_sid = allocate_unique_style_id(ref_docx, "NwpBodyIndented")
                style_remap = style_remap or {}
                for k in ("BodyText", "FirstParagraph", "Compact"):
                    style_remap[k] = nwp_normal_body_sid
        else:
            canonical_theme = resolve_theme_name(theme_name)
            if theme_json is None and canonical_theme != theme_name:
                print(f"[INFO] Legacy theme alias '{theme_name}' resolved to '{canonical_theme}'")
            theme_path = theme_json if theme_json is not None else resolve_theme_path(theme_name)
            if not theme_path.exists():
                raise FileNotFoundError(f"Unknown theme: {theme_path}")
            theme = json.loads(theme_path.read_text(encoding="utf-8"))
            if raw_override_dict:
                theme = apply_style_overrides(theme, raw_override_dict)
            eff_polish_mode = "full" if polish_mode == "auto" else polish_mode
            style_remap = None
            nwp_normal_body_sid = None
            ref_docx = tmp / f"reference-{canonical_theme}.docx"

        typo = theme.setdefault("typography", {})
        if subtitle is not None:
            typo["subtitle_text"] = subtitle
        if kicker is not None:
            typo["kicker_text"] = kicker
        if header_left is not None:
            typo["header_left"] = header_left
        if header_right is not None:
            typo["header_right"] = header_right
        if no_indent:
            typo["first_line_chars"] = 0
            typo["first_line_indent_dxa"] = 0

        effective_theme_path = tmp / "effective_theme.json"
        effective_theme_path.write_text(json.dumps(theme, ensure_ascii=False, indent=2), encoding="utf-8")

        if from_template is None:
            build_reference_docx(effective_theme_path, ref_docx)

        staged_md, svg_by_sha256, image_rewrite_json = _prepare_dual_track_markdown(input_md, tmp)
        if strip_md_heading_nums:
            staged_md.write_text(
                strip_markdown_heading_numbers(staged_md.read_text(encoding="utf-8")),
                encoding="utf-8",
            )

        if resolved_compiler == "quarto":
            _compile_with_quarto(
                staged_md,
                ref_docx,
                SEMANTIC_LUA_FILTER,
                raw_docx,
                input_md.parent,
                bibliography,
                csl,
                image_rewrite_json=image_rewrite_json,
            )
        else:
            _compile_with_pandoc(
                staged_md,
                ref_docx,
                SEMANTIC_LUA_FILTER,
                raw_docx,
                input_md.parent,
                bibliography,
                csl,
                image_rewrite_json=image_rewrite_json,
            )

        polish_docx(
            raw_docx,
            effective_theme_path,
            out_docx,
            polish_mode=eff_polish_mode,
            style_remap=style_remap,
        )

        if nwp_normal_body_sid is not None:
            ensure_normal_indented_body_style(out_docx, raw_override_dict["body"], theme, style_id=nwp_normal_body_sid)

        svg_count = embed_svg_blips(out_docx, svg_by_sha256=svg_by_sha256)
        if svg_count > 0:
            print(f"[OK] Embedded {svg_count} native vector SVG blip(s) alongside PNG fallback")

        if keep_frontmatter and tpl_profile is not None and tpl_profile.get("has_frontmatter"):
            fm_repl = json.loads(frontmatter_map.read_text(encoding="utf-8")) if frontmatter_map else None
            spliced_docx = tmp / "spliced.docx"
            n_nodes = splice_frontmatter_from_template(
                Path(tpl_profile["source_template_docx"]),
                out_docx,
                spliced_docx,
                replacements=fm_repl,
            )
            shutil.copy2(spliced_docx, out_docx)
            print(f"[OK] Preserved template front-matter ({n_nodes} node(s)) ahead of body")
        elif cover_json is not None and cover_json.exists():
            cover_meta = json.loads(cover_json.read_text(encoding="utf-8"))
            shelled = tmp / "shelled.docx"
            prepend_cover_and_toc(out_docx, theme, cover_meta, shelled, include_toc=include_toc)
            shutil.copy2(shelled, out_docx)
            print(f"[OK] Prepended Cover Page & {'Auto-TOC' if include_toc else 'No-TOC'} shell")

        print(f"[OK] Native Word generated ({resolved_compiler}, mode={eff_polish_mode}): {out_docx}")

    _maybe_export_and_preview(
        out_docx=out_docx,
        out_pdf=out_pdf,
        embed_fonts=embed_fonts,
        pdf_engine=pdf_engine,
        preview_dir=preview_dir,
        stage_dir=stage_dir,
    )


def main(argv: list[str] | None = None) -> None:
    themes = list_theme_names(include_aliases=True)
    ap = argparse.ArgumentParser(description="Cross-platform native Word (.docx) publishing pipeline.")
    ap.add_argument("input_md", type=Path, nargs="?", help="Input Markdown (.md) or Quarto (.qmd) document.")
    ap.add_argument("--theme", choices=themes, default=DEFAULT_THEME)
    ap.add_argument("--theme-json", type=Path, default=None, help="Optional full theme JSON path (overrides --theme).")
    ap.add_argument("--style-override", type=Path, default=None, help="Sparse human-friendly style override JSON deep-merged onto base theme.")
    ap.add_argument("--set", dest="set_overrides", action="append", default=[], help="Repeatable key=value style override (e.g. --set body.size=小四 --set body.line_spacing=exact:22pt).")
    ap.add_argument("--from-template", type=Path, default=None, help="User .docx/.dotx template or extracted template pack directory.")
    ap.add_argument("--polish-mode", choices=["auto", "full", "template-strict", "template-enhanced"], default="auto")
    ap.add_argument("--keep-frontmatter", action="store_true", help="Preserve cover/front-matter sections from --from-template.")
    ap.add_argument("--frontmatter-map", type=Path, default=None, help="JSON map of text replacements applied inside preserved front-matter.")
    ap.add_argument("--strip-md-heading-nums", action="store_true", help="Strip literal numbers from Markdown headings when template auto-numbers headings.")
    ap.add_argument("--subtitle", type=str, default=None, help="Document subtitle (or official doc issue number when paired with --kicker in gov_official).")
    ap.add_argument("--kicker", type=str, default=None, help="Top label above H1 (business/briefing/tech_spec) or red agency header in gov_official.")
    ap.add_argument("--header-left", type=str, default=None, help="Running header left text (pages 2+).")
    ap.add_argument("--header-right", type=str, default=None, help="Running header right text (pages 2+).")
    ap.add_argument("--no-indent", action="store_true", help="Disable Chinese 2-char first-line indent.")
    ap.add_argument("--compiler", choices=["auto", "quarto", "pandoc"], default="auto")
    ap.add_argument("--out", type=Path, required=True)
    ap.add_argument("--pdf", type=Path, default=None)
    ap.add_argument("--preview-dir", type=Path, default=None)
    ap.add_argument("--embed-fonts", action="store_true", help="Embed subsetted TrueType fonts inside .docx via MS Word (macOS).")
    ap.add_argument("--cover-json", type=Path, default=None, help="Optional JSON to prepend Cover Page + Auto-TOC shell.")
    ap.add_argument("--no-toc", action="store_true", help="Omit Auto-TOC page when --cover-json is used.")
    ap.add_argument("--bibliography", type=Path, default=None)
    ap.add_argument("--csl", type=Path, default=None)
    ap.add_argument("--pdf-engine", choices=["auto", "word", "libreoffice"], default="auto")
    ap.add_argument("--stage-dir", type=Path, default=None, help="Custom fixed staging directory for MS Word export.")
    # Fixed-structure Word template via docxtpl
    ap.add_argument("--template-docx", type=Path, default=None, help="Fixed Jinja2 .docx template (docxtpl mode).")
    ap.add_argument("--data-json", type=Path, default=None, help="JSON context for --template-docx.")
    args = ap.parse_args(argv)

    if args.template_docx is not None:
        if args.data_json is None:
            ap.error("--data-json is required when using --template-docx")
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
        return

    if args.input_md is None:
        ap.error("Provide input_md (.md/.qmd) or --template-docx")

    build_document(
        input_md=args.input_md.resolve(),
        theme_name=args.theme,
        out_docx=args.out.resolve(),
        out_pdf=args.pdf.resolve() if args.pdf else None,
        preview_dir=args.preview_dir.resolve() if args.preview_dir else None,
        compiler=args.compiler,
        embed_fonts=args.embed_fonts,
        cover_json=args.cover_json.resolve() if args.cover_json else None,
        include_toc=not args.no_toc,
        bibliography=args.bibliography.resolve() if args.bibliography else None,
        csl=args.csl.resolve() if args.csl else None,
        pdf_engine=args.pdf_engine,
        theme_json=args.theme_json.resolve() if args.theme_json else None,
        subtitle=args.subtitle,
        kicker=args.kicker,
        header_left=args.header_left,
        header_right=args.header_right,
        no_indent=args.no_indent,
        stage_dir=args.stage_dir.resolve() if args.stage_dir else None,
        style_override=args.style_override.resolve() if args.style_override else None,
        set_overrides=args.set_overrides,
        from_template=args.from_template.resolve() if args.from_template else None,
        polish_mode=args.polish_mode,
        keep_frontmatter=args.keep_frontmatter,
        frontmatter_map=args.frontmatter_map.resolve() if args.frontmatter_map else None,
        strip_md_heading_nums=args.strip_md_heading_nums,
    )


if __name__ == "__main__":
    main()
