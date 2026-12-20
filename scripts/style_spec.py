#!/usr/bin/env python3
"""Human-friendly Word typography unit parser and composable style-override engine.

Supports:
  - Chinese typography font sizes (初号..八号, e.g. 三号=16pt, 小四=12pt, 五号=10.5pt) & pt values
  - Physical lengths in cm, mm, in, pt, dxa (twips)
  - Auto multiplier line spacing (1.5x, 1.25) AND exact/atLeast fixed leading (exact:20pt, 22pt)
  - Hex colors and friendly color names
  - Deep-merging sparse override JSONs and CLI `--set key=value` assignments onto any base theme
"""

from __future__ import annotations

import copy
import difflib
import re
from typing import Any

# Standard Chinese Word typography sizes (in pt)
CN_FONT_SIZES_PT: dict[str, float] = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
    "七号": 5.5,
    "八号": 5.0,
}

PAGE_PRESETS_DXA: dict[str, tuple[int, int]] = {
    "a4": (11906, 16838),
    "letter": (12240, 15840),
    "b5": (10319, 14572),
    "a3": (16838, 23811),
}

COLOR_ALIASES: dict[str, str] = {
    "black": "000000",
    "ink": "18181B",
    "charcoal": "1F2937",
    "slate": "334155",
    "gray": "6B7280",
    "grey": "6B7280",
    "muted": "5C6470",
    "navy": "1E3A5F",
    "blue": "1D4ED8",
    "red": "B91C1C",
    "crimson": "991B1B",
    "burgundy": "6B1D2A",
    "green": "166534",
    "teal": "115E59",
    "amber": "B45309",
    "white": "FFFFFF",
}

DXA_PER_INCH = 1440.0
DXA_PER_CM = DXA_PER_INCH / 2.54
DXA_PER_MM = DXA_PER_CM / 10.0
DXA_PER_PT = 20.0


def parse_bool(val: Any) -> bool:
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(val)
    s = str(val).strip().lower()
    if s in ("true", "1", "yes", "on", "y"):
        return True
    if s in ("false", "0", "no", "off", "n"):
        return False
    raise ValueError(f"Invalid boolean value: {val!r}")


def parse_color(val: Any) -> str:
    s = str(val).strip()
    if not s:
        raise ValueError("Empty color value")
    low = s.lower()
    if low in COLOR_ALIASES:
        return COLOR_ALIASES[low]
    hx = s.lstrip("#").upper()
    if len(hx) == 3 and re.fullmatch(r"[0-9A-F]{3}", hx):
        hx = "".join(ch * 2 for ch in hx)
    if not re.fullmatch(r"[0-9A-F]{6}", hx):
        raise ValueError(f"Invalid color: {val!r} (expected 6-digit hex like #1F2937 or alias)")
    return hx


def parse_font_size_half_pt(val: Any) -> int:
    """Parse Chinese size name (e.g. 小四), pt string ('12pt', '10.5pt'), or raw half-pt integer."""
    if isinstance(val, int):
        return val
    if isinstance(val, float):
        return int(round(val * 2)) if val <= 72 else int(round(val))
    s = str(val).strip()
    if s in CN_FONT_SIZES_PT:
        return int(round(CN_FONT_SIZES_PT[s] * 2))
    m = re.fullmatch(r"([0-9]+(?:\.[0-9]+)?)\s*(?:pt|磅)", s, flags=re.IGNORECASE)
    if m:
        return int(round(float(m.group(1)) * 2))
    m_hp = re.fullmatch(r"([0-9]+)\s*(?:hp|halfpt)?", s, flags=re.IGNORECASE)
    if m_hp:
        return int(m_hp.group(1))
    raise ValueError(f"Invalid font size: {val!r} (examples: 小四, 12pt, 10.5pt, 24)")


def parse_length_dxa(val: Any) -> int:
    """Parse physical length ('2.54cm', '25.4mm', '1in', '12pt', '240dxa', or raw int dxa)."""
    if isinstance(val, (int, float)):
        return int(round(val))
    s = str(val).strip().lower()
    m = re.fullmatch(r"(-?[0-9]+(?:\.[0-9]+)?)\s*(cm|mm|in|inch|pt|磅|dxa|twip)?", s)
    if not m:
        raise ValueError(f"Invalid length: {val!r} (examples: 2.54cm, 20mm, 1in, 12pt, 240)")
    num = float(m.group(1))
    unit = m.group(2) or "dxa"
    if unit == "cm":
        return int(round(num * DXA_PER_CM))
    if unit == "mm":
        return int(round(num * DXA_PER_MM))
    if unit in ("in", "inch"):
        return int(round(num * DXA_PER_INCH))
    if unit in ("pt", "磅"):
        return int(round(num * DXA_PER_PT))
    return int(round(num))


def parse_line_spacing(val: Any) -> tuple[int, str]:
    """Parse line spacing into (w:line value, w:lineRule).

    Examples:
      - '1.5x' / '1.5' / 1.5 -> (360, 'auto')
      - 'exact:20pt' / '20pt' / '固定值20磅' -> (400, 'exact')
      - 'atLeast:22pt' / '最小值22磅' -> (440, 'atLeast')
      - 314 (raw OOXML 240ths int >= 120) -> (314, 'auto')
    """
    if isinstance(val, dict):
        line_raw = val.get("line", val.get("value", 240))
        rule = str(val.get("rule", val.get("line_rule", "auto")))
        if isinstance(line_raw, str):
            lv, inferred = parse_line_spacing(line_raw)
            return lv, val.get("rule", val.get("line_rule", inferred))
        return int(round(line_raw)), rule
    if isinstance(val, int) and val >= 120:
        return val, "auto"
    if isinstance(val, (int, float)):
        return int(round(float(val) * 240)), "auto"

    s = str(val).strip()
    m_exact = re.fullmatch(r"(?:exact\s*:\s*|固定值\s*)?([0-9]+(?:\.[0-9]+)?)\s*(?:pt|磅)", s, flags=re.IGNORECASE)
    if m_exact:
        return int(round(float(m_exact.group(1)) * DXA_PER_PT)), "exact"

    m_atleast = re.fullmatch(r"(?:atleast\s*:\s*|最小值\s*)([0-9]+(?:\.[0-9]+)?)\s*(?:pt|磅)", s, flags=re.IGNORECASE)
    if m_atleast:
        return int(round(float(m_atleast.group(1)) * DXA_PER_PT)), "atLeast"

    m_mult = re.fullmatch(r"([0-9]+(?:\.[0-9]+)?)\s*(?:x|倍)?", s, flags=re.IGNORECASE)
    if m_mult:
        num = float(m_mult.group(1))
        if num >= 120:
            return int(round(num)), "auto"
        return int(round(num * 240)), "auto"

    raise ValueError(f"Invalid line spacing: {val!r} (examples: 1.5x, exact:20pt, 22pt, atLeast:20pt)")


def parse_first_line_chars(val: Any) -> int:
    """Normalize Chinese first-line indent to OOXML hundredths of a character (2 chars -> 200)."""
    if isinstance(val, (int, float)):
        num = float(val)
        return int(round(num * 100)) if 0 <= num <= 10 else int(round(num))
    s = str(val).strip().lower()
    m = re.fullmatch(r"([0-9]+(?:\.[0-9]+)?)\s*(?:ch|char|chars|字符)?", s)
    if not m:
        raise ValueError(f"Invalid first-line indent chars: {val!r}")
    num = float(m.group(1))
    return int(round(num * 100)) if 0 <= num <= 10 else int(round(num))


def parse_set_assignments(items: list[str]) -> dict[str, Any]:
    """Convert repeatable CLI `--set key.path=value` arguments into a nested dict."""
    out: dict[str, Any] = {}
    for item in items:
        if "=" not in item:
            raise ValueError(f"Invalid --set argument (expected key=value): {item!r}")
        key_path, raw_val = item.split("=", 1)
        parts = [p.strip() for p in key_path.strip().split(".") if p.strip()]
        if not parts:
            raise ValueError(f"Empty key in --set: {item!r}")
        cur = out
        for p in parts[:-1]:
            nxt = cur.get(p)
            if not isinstance(nxt, dict):
                nxt = {}
                cur[p] = nxt
            cur = nxt
        cur[parts[-1]] = raw_val.strip()
    return out


def _deep_merge_raw(dst: dict, src: dict) -> dict:
    for k, v in src.items():
        if isinstance(v, dict) and isinstance(dst.get(k), dict):
            _deep_merge_raw(dst[k], v)
        else:
            dst[k] = copy.deepcopy(v)
    return dst


RAW_THEME_SECTIONS: set[str] = {"fonts", "sizes_half_pt", "colors", "typography"}
THEME_METADATA_KEYS: set[str] = {"name", "display_name", "scenario", "description"}

HEADING_LEVEL_KEYS: set[str] = {
    "font_cjk",
    "font_latin",
    "size",
    "color",
    "bold",
    "italic",
    "align",
    "first_line_chars",
    "space_before",
    "space_after",
    "line_spacing",
    "page_break_before",
    "style",
    "before",
    "after",
    "line",
    "line_rule",
}

OVERRIDE_SCHEMA: dict[str, set[str]] = {
    "page": {
        "size",
        "width",
        "height",
        "width_dxa",
        "height_dxa",
        "margin_top_dxa",
        "margin_bottom_dxa",
        "margin_left_dxa",
        "margin_right_dxa",
        "header_dxa",
        "footer_dxa",
        "wide_bleed_dxa",
        "gutter_dxa",
        "margin_top",
        "margin_bottom",
        "margin_left",
        "margin_right",
        "header",
        "footer",
        "gutter",
        "wide_bleed",
        "margins",
        "orientation",
        "different_first_page",
        "odd_even_headers",
    },
    "body": {
        "font_cjk",
        "font_latin",
        "size",
        "list_size",
        "color",
        "line_spacing",
        "space_before",
        "space_after",
        "first_line_chars",
        "first_line_indent",
        "align",
    },
    "headings": {"font_cjk", "font_latin", "color", "h1", "h2", "h3", "h4"},
    "callout": {"font_cjk", "font_latin", "size", "bg", "border", "style"},
    "table": {
        "style",
        "header_bg",
        "header_text",
        "header_bold",
        "zebra_bg",
        "border_color",
        "border_strong_color",
        "font_size",
        "dense_font_size",
        "threeparttable",
        "wide_bleed",
    },
    "header_footer": {
        "header_left",
        "header_center",
        "header_right",
        "header_even_left",
        "header_even_center",
        "header_even_right",
        "header_rule",
        "footer_style",
        "footer_align",
        "size",
    },
    "code": {"font_latin", "font_cjk", "size", "color", "bg", "pill"},
    "math": {"font"},
}


def _unknown_key_error(path: str, bad_key: str, allowed: set[str]) -> ValueError:
    prefix = f"{path}." if path else ""
    matches = difflib.get_close_matches(bad_key, sorted(allowed), n=3, cutoff=0.45)
    hint = f" (did you mean: {', '.join(repr(prefix + m) for m in matches)}?)" if matches else ""
    return ValueError(f"Unknown style override key {prefix + bad_key!r}{hint}")


def validate_style_overrides(overrides: dict[str, Any]) -> None:
    """Fail fast on unknown override sections or misspelled keys instead of silently ignoring them."""
    if not isinstance(overrides, dict):
        raise ValueError(f"Style overrides must be a JSON object, got {type(overrides).__name__}")
    allowed_top = set(OVERRIDE_SCHEMA) | RAW_THEME_SECTIONS | THEME_METADATA_KEYS
    for sec, val in overrides.items():
        if sec.startswith(("$", "_")):
            continue
        if sec not in allowed_top:
            raise _unknown_key_error("", sec, allowed_top)
        if sec in THEME_METADATA_KEYS:
            if not isinstance(val, str):
                raise ValueError(f"Style override metadata {sec!r} must be a string, got {type(val).__name__}")
            continue
        if not isinstance(val, dict):
            raise ValueError(f"Style override section {sec!r} must be an object, got {type(val).__name__}")
        if sec in RAW_THEME_SECTIONS:
            continue
        allowed_sub = OVERRIDE_SCHEMA[sec]
        for k, subval in val.items():
            if k.startswith(("$", "_")):
                continue
            if k not in allowed_sub:
                raise _unknown_key_error(sec, k, allowed_sub)
            if sec == "headings" and k in ("h1", "h2", "h3", "h4"):
                if not isinstance(subval, dict):
                    raise ValueError(f"Style override 'headings.{k}' must be an object, got {type(subval).__name__}")
                for hk in subval:
                    if hk.startswith(("$", "_")):
                        continue
                    if hk not in HEADING_LEVEL_KEYS:
                        raise _unknown_key_error(f"headings.{k}", hk, HEADING_LEVEL_KEYS)


def apply_style_overrides(base_theme: dict[str, Any], overrides: dict[str, Any]) -> dict[str, Any]:
    """Deep-merge human-friendly style overrides onto a theme dictionary without mutating the input."""
    validate_style_overrides(overrides)
    theme = copy.deepcopy(base_theme)
    pg = theme.setdefault("page", {})
    fonts = theme.setdefault("fonts", {})
    sizes = theme.setdefault("sizes_half_pt", {})
    colors = theme.setdefault("colors", {})
    typo = theme.setdefault("typography", {})
    headings = theme.setdefault("headings", {})
    tbl_cfg = theme.setdefault("table", {})
    hf_cfg = theme.setdefault("header_footer", {})

    # 1. Raw legacy top-level sections pass through first
    for raw_sec in ("fonts", "sizes_half_pt", "colors", "typography"):
        if isinstance(overrides.get(raw_sec), dict):
            for k, v in overrides[raw_sec].items():
                if raw_sec == "sizes_half_pt":
                    theme[raw_sec][k] = parse_font_size_half_pt(v)
                elif raw_sec == "colors":
                    theme[raw_sec][k] = parse_color(v)
                else:
                    theme[raw_sec][k] = v

    # 2. Page setup
    if isinstance(overrides.get("page"), dict):
        op = overrides["page"]
        if "size" in op:
            preset = PAGE_PRESETS_DXA.get(str(op["size"]).strip().lower())
            if preset is None:
                raise ValueError(f"Unknown page.size preset: {op['size']!r} (choices: A4, Letter, B5, A3)")
            pg["width_dxa"], pg["height_dxa"] = preset
        if "width" in op:
            pg["width_dxa"] = parse_length_dxa(op["width"])
        if "height" in op:
            pg["height_dxa"] = parse_length_dxa(op["height"])
        for raw_k in ("width_dxa", "height_dxa", "margin_top_dxa", "margin_bottom_dxa", "margin_left_dxa", "margin_right_dxa", "header_dxa", "footer_dxa", "wide_bleed_dxa", "gutter_dxa"):
            if raw_k in op:
                pg[raw_k] = parse_length_dxa(op[raw_k])
        for friendly, target in (
            ("margin_top", "margin_top_dxa"),
            ("margin_bottom", "margin_bottom_dxa"),
            ("margin_left", "margin_left_dxa"),
            ("margin_right", "margin_right_dxa"),
            ("header", "header_dxa"),
            ("footer", "footer_dxa"),
            ("gutter", "gutter_dxa"),
            ("wide_bleed", "wide_bleed_dxa"),
        ):
            if friendly in op:
                pg[target] = parse_length_dxa(op[friendly])
        if "margins" in op:
            m_val = parse_length_dxa(op["margins"])
            pg["margin_top_dxa"] = pg["margin_bottom_dxa"] = pg["margin_left_dxa"] = pg["margin_right_dxa"] = m_val
        if "orientation" in op:
            ori = str(op["orientation"]).strip().lower()
            if ori not in ("portrait", "landscape"):
                raise ValueError(f"Invalid page.orientation: {op['orientation']!r}")
            pg["orientation"] = ori
        if "different_first_page" in op:
            pg["different_first_page"] = parse_bool(op["different_first_page"])
        if "odd_even_headers" in op:
            pg["odd_even_headers"] = parse_bool(op["odd_even_headers"])

    # 3. Body typography
    if isinstance(overrides.get("body"), dict):
        ob = overrides["body"]
        if "font_cjk" in ob:
            fonts["cjk_body"] = str(ob["font_cjk"])
        if "font_latin" in ob:
            fonts["latin_body"] = str(ob["font_latin"])
        if "size" in ob:
            sizes["body"] = parse_font_size_half_pt(ob["size"])
            sizes.setdefault("list", sizes["body"])
            if "list_size" not in ob:
                sizes["list"] = sizes["body"]
        if "list_size" in ob:
            sizes["list"] = parse_font_size_half_pt(ob["list_size"])
        if "color" in ob:
            colors["ink"] = parse_color(ob["color"])
        if "line_spacing" in ob:
            lv, lr = parse_line_spacing(ob["line_spacing"])
            typo["body_line"] = lv
            typo["body_line_rule"] = lr
        if "space_before" in ob:
            typo["body_before"] = parse_length_dxa(ob["space_before"])
        if "space_after" in ob:
            typo["body_after"] = parse_length_dxa(ob["space_after"])
        if "first_line_chars" in ob:
            typo["first_line_chars"] = parse_first_line_chars(ob["first_line_chars"])
        if "first_line_indent" in ob:
            typo["first_line_indent_dxa"] = parse_length_dxa(ob["first_line_indent"])
            typo["first_line_chars"] = 0
        if "align" in ob:
            typo["body_align"] = str(ob["align"]).strip().lower()

    # 4. Headings (h1..h4 independent overrides)
    if isinstance(overrides.get("headings"), dict):
        oh = overrides["headings"]
        if "font_cjk" in oh:
            fonts["cjk_heading"] = str(oh["font_cjk"])
        if "font_latin" in oh:
            fonts["latin_heading"] = str(oh["font_latin"])
        if "color" in oh:
            colors["heading"] = parse_color(oh["color"])
        for level in ("h1", "h2", "h3", "h4"):
            if isinstance(oh.get(level), dict):
                src = oh[level]
                dst = headings.setdefault(level, {})
                if "font_cjk" in src:
                    dst["font_cjk"] = str(src["font_cjk"])
                if "font_latin" in src:
                    dst["font_latin"] = str(src["font_latin"])
                if "size" in src:
                    sz_val = parse_font_size_half_pt(src["size"])
                    dst["size"] = sz_val
                    if level == "h1":
                        sizes["title"] = sz_val
                    else:
                        sizes[level] = sz_val
                if "color" in src:
                    dst["color"] = parse_color(src["color"])
                if "bold" in src:
                    dst["bold"] = parse_bool(src["bold"])
                if "italic" in src:
                    dst["italic"] = parse_bool(src["italic"])
                if "align" in src:
                    dst["align"] = str(src["align"]).strip().lower()
                if "first_line_chars" in src:
                    dst["first_line_chars"] = parse_first_line_chars(src["first_line_chars"])
                if "space_before" in src:
                    dst["before"] = parse_length_dxa(src["space_before"])
                elif "before" in src:
                    dst["before"] = parse_length_dxa(src["before"])
                if "space_after" in src:
                    dst["after"] = parse_length_dxa(src["space_after"])
                elif "after" in src:
                    dst["after"] = parse_length_dxa(src["after"])
                if "line_spacing" in src:
                    lv, lr = parse_line_spacing(src["line_spacing"])
                    dst["line"] = lv
                    dst["line_rule"] = lr
                elif "line" in src:
                    dst["line"] = int(src["line"])
                    if "line_rule" in src:
                        dst["line_rule"] = str(src["line_rule"])
                if "page_break_before" in src:
                    dst["page_break_before"] = parse_bool(src["page_break_before"])
                if "style" in src:
                    dst["style"] = str(src["style"]).strip().lower()

    # 5. Callout / Abstract
    if isinstance(overrides.get("callout"), dict):
        oc = overrides["callout"]
        if "font_cjk" in oc:
            fonts["cjk_callout"] = str(oc["font_cjk"])
        if "font_latin" in oc:
            fonts["latin_callout"] = str(oc["font_latin"])
        if "size" in oc:
            sizes["callout"] = parse_font_size_half_pt(oc["size"])
        if "bg" in oc:
            colors["callout_bg"] = parse_color(oc["bg"])
        if "border" in oc:
            colors["callout_border"] = parse_color(oc["border"])
        if "style" in oc:
            typo["callout_style"] = str(oc["style"]).strip().lower()

    # 6. Tables
    if isinstance(overrides.get("table"), dict):
        ot = overrides["table"]
        if "style" in ot:
            st = str(ot["style"]).strip().lower()
            if st not in ("booktabs", "grid", "minimal_rows", "modern_tinted", "business_clean"):
                raise ValueError(f"Invalid table.style: {ot['style']!r}")
            typo["table_style"] = st
        if "header_bg" in ot:
            colors["table_header_bg"] = parse_color(ot["header_bg"])
        if "header_text" in ot:
            colors["table_header_text"] = parse_color(ot["header_text"])
        if "header_bold" in ot:
            tbl_cfg["header_bold"] = parse_bool(ot["header_bold"])
        if "zebra_bg" in ot:
            colors["table_zebra_bg"] = parse_color(ot["zebra_bg"])
            tbl_cfg["zebra"] = colors["table_zebra_bg"].upper() != "FFFFFF"
        if "border_color" in ot:
            colors["table_rule_light"] = parse_color(ot["border_color"])
        if "border_strong_color" in ot:
            colors["table_rule_strong"] = parse_color(ot["border_strong_color"])
        if "font_size" in ot:
            sizes["table"] = parse_font_size_half_pt(ot["font_size"])
        if "dense_font_size" in ot:
            sizes["dense_table"] = parse_font_size_half_pt(ot["dense_font_size"])
        if "threeparttable" in ot:
            typo["threeparttable"] = parse_bool(ot["threeparttable"])
        if "wide_bleed" in ot:
            if not parse_bool(ot["wide_bleed"]):
                pg["wide_bleed_dxa"] = 0
            elif pg.get("wide_bleed_dxa", 0) == 0:
                pg["wide_bleed_dxa"] = 210

    # 7. Header & Footer
    if isinstance(overrides.get("header_footer"), dict):
        ohf = overrides["header_footer"]
        if "header_left" in ohf:
            typo["header_left"] = str(ohf["header_left"])
        if "header_center" in ohf:
            hf_cfg["header_center"] = str(ohf["header_center"])
        if "header_right" in ohf:
            typo["header_right"] = str(ohf["header_right"])
        if "header_even_left" in ohf:
            hf_cfg["header_even_left"] = str(ohf["header_even_left"])
            pg["odd_even_headers"] = True
        if "header_even_center" in ohf:
            hf_cfg["header_even_center"] = str(ohf["header_even_center"])
            pg["odd_even_headers"] = True
        if "header_even_right" in ohf:
            hf_cfg["header_even_right"] = str(ohf["header_even_right"])
            pg["odd_even_headers"] = True
        if "header_rule" in ohf:
            val = ohf["header_rule"]
            if str(val).strip().lower() in ("none", "false", "0"):
                hf_cfg["header_rule_none"] = True
            else:
                colors["header_rule"] = parse_color(val)
                hf_cfg["header_rule_none"] = False
        if "footer_style" in ohf:
            fs = str(ohf["footer_style"]).strip().lower()
            if fs not in ("dash_number", "page_of_total", "plain_number", "gov_dash_page", "none"):
                raise ValueError(f"Invalid header_footer.footer_style: {ohf['footer_style']!r}")
            typo["footer_style"] = fs
        if "footer_align" in ohf:
            fa = str(ohf["footer_align"]).strip().lower()
            if fa not in ("left", "center", "right"):
                raise ValueError(f"Invalid header_footer.footer_align: {ohf['footer_align']!r}")
            hf_cfg["footer_align"] = fa
        if "size" in ohf:
            sizes["header_footer"] = parse_font_size_half_pt(ohf["size"])

    # 8. Code & Math
    if isinstance(overrides.get("code"), dict):
        ocd = overrides["code"]
        if "font_latin" in ocd:
            fonts["code_latin"] = str(ocd["font_latin"])
        if "font_cjk" in ocd:
            fonts["code_cjk"] = str(ocd["font_cjk"])
        if "size" in ocd:
            sizes["code"] = parse_font_size_half_pt(ocd["size"])
        if "color" in ocd:
            colors["code_text"] = parse_color(ocd["color"])
        if "bg" in ocd:
            colors["code_bg"] = parse_color(ocd["bg"])
        if "pill" in ocd:
            typo["code_pill"] = parse_bool(ocd["pill"])

    if isinstance(overrides.get("math"), dict) and "font" in overrides["math"]:
        fonts["math"] = str(overrides["math"]["font"])

    return theme
