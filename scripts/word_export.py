#!/usr/bin/env python3
"""Microsoft Word PDF export + safe TrueType font embedding merger (macOS), with cross-platform guards.

Staging priority to avoid repeated macOS Word sandbox Grant-Access dialogs:
  1. Explicit `--stage-dir` or `$NWP_STAGE_DIR` environment variable.
  2. Self-contained skill staging directory (`<skill_dir>/_word_stage/`, gitignored) —
     keeps zero external clutter so uninstalling the skill removes all staging state cleanly.
  3. Word's native Group Container (`~/Library/Group Containers/UBF8T346G9.Office/TemporaryItems/`)
     when writable by the calling process.
  4. User-home fallback (`~/.native-word-publisher/_word_stage/`) only when `<skill_dir>` is read-only.

All staging modes overwrite 3 fixed filenames (`stage_in.docx`, `stage_out.pdf`, `stage_emb.docx`)
in-place so a one-time folder-level Grant Access bookmark in Microsoft Word persists permanently.
"""

from __future__ import annotations

import io
import os
import shutil
import subprocess
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

from nwp_paths import IS_MACOS, OFFICE_TMP_ROOT, SKILL_STAGE_DIR, WORD_APPLESCRIPT, default_fallback_stage_dir
from ooxml_utils import (
    CT_NS,
    SETTINGS_ORDER,
    W_NS,
    ensure_content_types_complete,
    get_or_create,
    parse_xml,
    qn,
    remove_children,
    sanitize_docx_bytes,
    serialize_xml,
    sort_children,
)


def _strip_dirty_fields(xml_bytes: bytes) -> bytes:
    """Remove w:dirty attributes on w:fldChar nodes so Word never pops an interactive prompt on open."""
    if b"dirty=" not in xml_bytes:
        return xml_bytes
    root, ns = parse_xml(xml_bytes)
    dirty_attr = qn("w:dirty")
    changed = False
    for el in root.findall(f".//{{{W_NS}}}fldChar"):
        if dirty_attr in el.attrib:
            del el.attrib[dirty_attr]
            changed = True
    return serialize_xml(root, ns) if changed else xml_bytes


def _stage_without_update_prompt(src: Path, dst: Path) -> dict:
    """Copy src -> dst in-place (preserving inode) while sanitizing OPC Content_Types,
    OOXML child ordering, drawing IDs, `w:updateFields`, and `w:fldChar[@w:dirty]` so
    Microsoft Word never pops 'unreadable content' or 'update fields?' modal dialogs.
    """
    sanitized_bytes, heal_report = sanitize_docx_bytes(src, strip_update_prompts=True)
    with open(dst, "wb") as fh:
        fh.write(sanitized_bytes)
    if IS_MACOS:
        subprocess.run(
            ["xattr", "-d", "com.apple.quarantine", str(dst)],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            check=False,
        )
    return heal_report


def _transplant_embedded_fonts(clean_docx: Path, word_saved_docx: Path, out_docx: Path) -> int:
    """Copy Word's subsetted TrueType font parts into our sanitized OOXML package so we keep
    BOTH native embedded fonts AND untouched custom OOXML / vector asvg:svgBlip SVGs.
    """
    sanitized_clean_bytes, _ = sanitize_docx_bytes(clean_docx, strip_update_prompts=True)
    with zipfile.ZipFile(word_saved_docx, "r") as zw:
        font_files = [n for n in zw.namelist() if n.startswith("word/fonts/")]
        if not font_files:
            if clean_docx != out_docx:
                out_docx.write_bytes(sanitized_clean_bytes)
            return 0
        ft_xml = zw.read("word/fontTable.xml")
        ft_rels = (
            zw.read("word/_rels/fontTable.xml.rels")
            if "word/_rels/fontTable.xml.rels" in zw.namelist()
            else None
        )
        font_blobs = {n: zw.read(n) for n in font_files}

    tmp_out = out_docx.with_suffix(".emb_tmp.docx")
    with zipfile.ZipFile(io.BytesIO(sanitized_clean_bytes), "r") as zin, zipfile.ZipFile(
        tmp_out, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        has_ft_rels = "word/_rels/fontTable.xml.rels" in zin.namelist()
        final_names = [n for n in zin.namelist() if not n.startswith("word/fonts/")] + list(font_blobs.keys())
        if ft_rels is not None and not has_ft_rels:
            final_names.append("word/_rels/fontTable.xml.rels")
        for item in zin.infolist():
            if item.filename.startswith("word/fonts/"):
                continue
            data = zin.read(item.filename)
            if item.filename == "word/fontTable.xml":
                data = ft_xml
            elif item.filename == "word/_rels/fontTable.xml.rels" and ft_rels is not None:
                data = ft_rels
            elif item.filename == "word/document.xml" or (
                item.filename.startswith(("word/header", "word/footer")) and item.filename.endswith(".xml")
            ):
                data = _strip_dirty_fields(data)
            elif item.filename == "word/settings.xml":
                s_root, s_ns = parse_xml(data)
                remove_children(s_root, ["w:updateFields"])
                get_or_create(s_root, "w:embedTrueTypeFonts")
                get_or_create(s_root, "w:saveSubsetFonts")
                sort_children(s_root, SETTINGS_ORDER)
                data = serialize_xml(s_root, s_ns)
            elif item.filename == "[Content_Types].xml":
                ct_root, ct_ns = parse_xml(data)
                exts = {
                    (el.get("Extension") or "").lower()
                    for el in ct_root
                    if el.tag == f"{{{CT_NS}}}Default"
                }
                for ext, ctype in (
                    ("odttf", "application/vnd.openxmlformats-officedocument.obfuscatedFont"),
                    ("ttf", "application/x-font-ttf"),
                ):
                    if ext not in exts:
                        d_el = ET.Element(f"{{{CT_NS}}}Default")
                        d_el.set("Extension", ext)
                        d_el.set("ContentType", ctype)
                        ct_root.insert(0, d_el)
                data, _ = ensure_content_types_complete(serialize_xml(ct_root, ct_ns), final_names)
            zout.writestr(item, data)

        if ft_rels is not None and not has_ft_rels:
            zout.writestr("word/_rels/fontTable.xml.rels", ft_rels)
        for fname, fblob in font_blobs.items():
            zout.writestr(fname, fblob)

    tmp_out.replace(out_docx)
    return len(font_blobs)


def _stage_candidates(stage_root: Path | None = None) -> list[tuple[Path, str]]:
    """Return ordered list of (path, mode) staging candidates."""
    if stage_root is not None:
        return [(stage_root, "custom")]
    env_stage = os.environ.get("NWP_STAGE_DIR")
    if env_stage:
        return [(Path(env_stage).expanduser(), "env_stage_dir")]
    cands: list[tuple[Path, str]] = [
        (SKILL_STAGE_DIR, "skill_local_stage"),
    ]
    if IS_MACOS:
        cands.append((OFFICE_TMP_ROOT / "agy_word_stage", "office_group_container"))
    cands.append((default_fallback_stage_dir(), "home_fallback_stage"))
    return cands


def resolve_stage_dir_readonly(stage_root: Path | None = None) -> tuple[Path | None, str]:
    """Inspect which staging directory would be selected without mutating the filesystem."""
    for cand, mode in _stage_candidates(stage_root):
        if cand.exists():
            if os.access(cand, os.W_OK):
                return cand, mode
        else:
            parent = cand.parent
            while not parent.exists() and parent != parent.parent:
                parent = parent.parent
            if parent.exists() and os.access(parent, os.W_OK):
                return cand, mode
    return None, "unavailable"


def _select_stage_dir(stage_root: Path | None) -> tuple[Path, str]:
    """Return writable (stage_dir, mode) using fixed filenames (never random PID paths)."""
    for cand, mode in _stage_candidates(stage_root):
        try:
            cand.mkdir(parents=True, exist_ok=True)
            probe = cand / ".write_check"
            probe.write_bytes(b"ok")
            probe.unlink(missing_ok=True)
            return cand, mode
        except OSError:
            continue

    raise PermissionError("No writable staging directory available for Word export.")


def export_via_word_silent(
    in_docx: Path,
    out_pdf: Path | None = None,
    embed_fonts_out_docx: Path | None = None,
    stage_root: Path | None = None,
) -> dict:
    """Run Microsoft Word PDF export and/or TrueType font embedding via fixed staging paths (macOS)."""
    if not IS_MACOS:
        raise RuntimeError(
            "Microsoft Word silent AppleScript export is available on macOS only. "
            "Use `--pdf-engine libreoffice` on Linux/Windows."
        )

    stage_dir, mode = _select_stage_dir(stage_root)

    staged_in = stage_dir / "stage_in.docx"
    staged_pdf = stage_dir / "stage_out.pdf"
    staged_emb = stage_dir / "stage_emb.docx"

    heal_report = _stage_without_update_prompt(in_docx, staged_in)
    if heal_report.get("healed_total", 0) > 0:
        details = {k: v for k, v in heal_report.items() if k != "healed_total" and v}
        print(
            f"[WARN] Auto-healed {heal_report['healed_total']} OPC/OOXML defect(s) before Word open: {details}. "
            + (
                "Font-embedded output will inherit these repairs."
                if embed_fonts_out_docx is not None
                else f"Run `nwp sanitize {in_docx}` so opening the source .docx directly in Word is also popup-free."
            )
        )

    result = {
        "pdf": None,
        "embedded_docx": None,
        "embedded_font_count": 0,
        "stage_mode": mode,
        "stage_dir": str(stage_dir),
        "healed_in_staging": heal_report["healed_total"],
    }

    cmd = [
        "osascript",
        str(WORD_APPLESCRIPT),
        str(staged_in),
        str(staged_pdf) if out_pdf is not None else "",
        str(staged_emb) if embed_fonts_out_docx is not None else "",
    ]
    subprocess.run(cmd, check=True)

    if out_pdf is not None and staged_pdf.exists():
        out_pdf.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(staged_pdf, out_pdf)
        result["pdf"] = str(out_pdf)

    if embed_fonts_out_docx is not None and staged_emb.exists():
        embed_fonts_out_docx.parent.mkdir(parents=True, exist_ok=True)
        cnt = _transplant_embedded_fonts(in_docx, staged_emb, embed_fonts_out_docx)
        result["embedded_docx"] = str(embed_fonts_out_docx)
        result["embedded_font_count"] = cnt

    return result


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="Word PDF export & TrueType font embedding (macOS).")
    ap.add_argument("in_docx", type=Path)
    ap.add_argument("--pdf", type=Path, default=None)
    ap.add_argument(
        "--embed-fonts",
        action="store_true",
        help="Embed TrueType fonts back into in_docx (or --out-docx).",
    )
    ap.add_argument("--out-docx", type=Path, default=None)
    ap.add_argument("--stage-dir", type=Path, default=None, help="Fixed staging folder for Word.")
    args = ap.parse_args()

    emb_target = None
    if args.embed_fonts:
        emb_target = (args.out_docx or args.in_docx).resolve()

    res = export_via_word_silent(
        in_docx=args.in_docx.resolve(),
        out_pdf=args.pdf.resolve() if args.pdf else None,
        embed_fonts_out_docx=emb_target,
        stage_root=args.stage_dir.resolve() if args.stage_dir else None,
    )
    print(f"[OK] Word export result: {res}")
