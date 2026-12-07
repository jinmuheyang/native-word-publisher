#!/usr/bin/env python3
"""Zero-tagging blank Word (.docx) form slot detector and format-preserving filler (`nwp fill-form`)."""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any
import xml.etree.ElementTree as ET

from ooxml_utils import (
    NS,
    PPR_ORDER,
    RPR_ORDER,
    W_NS,
    get_or_create,
    make_el,
    parse_xml,
    qn,
    remove_children,
    serialize_xml,
    sort_children,
)

PLACEHOLDER_PATTERNS = (
    re.compile(r"^[\s_＿\-—–·.。…/／]+$"),
    re.compile(r"^[（(]\s*(?:待填|待填写|请填写|必填|选填|填写[^）)]*|签字|盖章)\s*[）)]$"),
    re.compile(r"^年\s*月\s*日$"),
    re.compile(r"^20\d{0,2}\s*年\s*\d{0,2}\s*月\s*\d{0,2}\s*日$"),
    re.compile(r"^\[[^\]]{1,24}\]$"),
)

LABEL_ONLY_RE = re.compile(r"^([^\n]{1,26})[：:]\s*$")
PARA_BLANK_RE = re.compile(r"^([^\n：:]{1,22})[：:]\s*(?:[_＿\-—]{2,}|\s*)$")
CHECKBOX_CHARS = ("☐", "□", "☑", "■", "✓", "√")


def _norm_label(text: str) -> str:
    return re.sub(r"[\s：:*＊()（）]+", "", text).strip().lower()


def _cell_text(tc: ET.Element) -> str:
    return "\n".join("".join(p.itertext()).strip() for p in tc.findall("w:p", NS)).strip()


def _is_blank_or_placeholder(text: str) -> bool:
    s = text.strip()
    if not s:
        return True
    return any(pat.fullmatch(s) for pat in PLACEHOLDER_PATTERNS)


def _is_probable_label(text: str) -> bool:
    s = text.strip()
    if not s or _is_blank_or_placeholder(s):
        return False
    if "\n" in s:
        first = s.splitlines()[0].strip()
        if len(first) <= 20 and first.endswith(("：", ":")):
            return True
        return False
    return len(s) <= 22


def _is_label_plus_blank_cell(tc: ET.Element) -> tuple[bool, str]:
    """Detect narrative box cells containing a prompt header line + empty space (e.g. '指导教师意见：\\n')."""
    paras = tc.findall("w:p", NS)
    texts = ["".join(p.itertext()).strip() for p in paras]
    non_empty = [t for t in texts if t]
    if len(non_empty) == 1:
        m = LABEL_ONLY_RE.match(non_empty[0])
        if m and (len(paras) >= 2 or tc.find("./w:tcPr/w:gridSpan", NS) is not None):
            return True, m.group(1).strip()
    if len(non_empty) >= 2 and LABEL_ONLY_RE.match(non_empty[0]):
        tail = non_empty[1:]
        if all(_is_blank_or_placeholder(t) or "签字" in t or "年" in t and "月" in t for t in tail):
            return True, LABEL_ONLY_RE.match(non_empty[0]).group(1).strip()
    return False, ""


def _build_virtual_table_grid(tbl: ET.Element) -> list[list[dict[str, Any]]]:
    """Map OOXML table rows/cells to a 2D grid resolving gridSpan and vMerge."""
    rows = tbl.findall("w:tr", NS)
    grid: list[list[dict[str, Any]]] = []
    for r_idx, tr in enumerate(rows):
        row_cells: list[dict[str, Any]] = []
        col_cursor = 0
        for tc in tr.findall("w:tc", NS):
            tcpr = tc.find("w:tcPr", NS)
            span = 1
            vmerge_state = None
            if tcpr is not None:
                gs = tcpr.find("w:gridSpan", NS)
                if gs is not None and gs.get(qn("w:val")):
                    span = max(1, int(gs.get(qn("w:val"))))
                vm = tcpr.find("w:vMerge", NS)
                if vm is not None:
                    vmerge_state = vm.get(qn("w:val")) or "continue"

            # Resolve vertical merge continuation to the originating master cell above
            if vmerge_state == "continue" and r_idx > 0 and col_cursor < len(grid[r_idx - 1]):
                master = grid[r_idx - 1][col_cursor]
                entry = {
                    "tc": master["tc"],
                    "row": master["row"],
                    "col": master["col"],
                    "is_origin": False,
                    "span": span,
                }
            else:
                entry = {
                    "tc": tc,
                    "row": r_idx,
                    "col": col_cursor,
                    "is_origin": True,
                    "span": span,
                }

            for offset in range(span):
                cell_ref = dict(entry)
                if offset > 0:
                    cell_ref["is_origin"] = False
                row_cells.append(cell_ref)
            col_cursor += span
        grid.append(row_cells)
    return grid


def _extract_checkbox_options(text: str) -> list[dict[str, Any]]:
    opts: list[dict[str, Any]] = []
    for m in re.finditer(r"([☐□☑■])\s*([^\s☐□☑■，,；;]{1,20})", text):
        opts.append({"symbol": m.group(1), "label": m.group(2), "checked": m.group(1) in ("☑", "■")})
    return opts


def detect_form_slots_from_root(doc_root: ET.Element) -> dict[str, Any]:
    """Detect fillable blank table cells, narrative label-boxes, blank paragraphs, and checkboxes."""
    body = doc_root.find("w:body", NS)
    if body is None:
        return {"slots": [], "checkboxes": [], "table_count": 0, "fillable_slot_count": 0}

    slots: list[dict[str, Any]] = []
    checkboxes: list[dict[str, Any]] = []
    tables = [el for el in list(body) if el.tag == qn("w:tbl")]

    for t_idx, tbl in enumerate(tables):
        grid = _build_virtual_table_grid(tbl)
        seen_tcs: set[int] = set()
        for r_idx, row in enumerate(grid):
            for c_idx, cell in enumerate(row):
                tc = cell["tc"]
                if not cell["is_origin"] or id(tc) in seen_tcs:
                    continue
                seen_tcs.add(id(tc))
                txt = _cell_text(tc)

                for opt in _extract_checkbox_options(txt):
                    checkboxes.append({**opt, "location": f"T{t_idx}_R{r_idx}_C{c_idx}"})

                # Case 1: Single narrative cell containing label + blank space
                is_lbl_box, box_label = _is_label_plus_blank_cell(tc)
                if is_lbl_box:
                    slots.append(
                        {
                            "slot_id": f"T{t_idx}_R{r_idx}_C{c_idx}",
                            "kind": "table_cell",
                            "mode": "append_after_label",
                            "table": t_idx,
                            "row": r_idx,
                            "col": c_idx,
                            "span": cell["span"],
                            "label": box_label,
                            "current_text": txt,
                        }
                    )
                    continue

                # Case 2: Blank or placeholder value cell paired with left or top label cell
                if _is_blank_or_placeholder(txt):
                    label = ""
                    # Prefer immediate left cell
                    if c_idx > 0:
                        left_tc = row[c_idx - 1]["tc"]
                        left_txt = _cell_text(left_tc)
                        if _is_probable_label(left_txt):
                            label = left_txt.rstrip("：:").strip()
                    # Otherwise check cell directly above
                    if not label and r_idx > 0 and c_idx < len(grid[r_idx - 1]):
                        up_tc = grid[r_idx - 1][c_idx]["tc"]
                        up_txt = _cell_text(up_tc)
                        if _is_probable_label(up_txt):
                            label = up_txt.rstrip("：:").strip()
                    if label:
                        slots.append(
                            {
                                "slot_id": f"T{t_idx}_R{r_idx}_C{c_idx}",
                                "kind": "table_cell",
                                "mode": "replace",
                                "table": t_idx,
                                "row": r_idx,
                                "col": c_idx,
                                "span": cell["span"],
                                "label": label,
                                "current_text": txt,
                            }
                        )

    # Scan top-level paragraphs for `Label：____` or checkboxes
    paras = [el for el in list(body) if el.tag == qn("w:p")]
    for p_idx, p in enumerate(paras):
        ptxt = "".join(p.itertext()).strip()
        for opt in _extract_checkbox_options(ptxt):
            checkboxes.append({**opt, "location": f"P{p_idx}"})
        m = PARA_BLANK_RE.match(ptxt)
        if m:
            slots.append(
                {
                    "slot_id": f"P{p_idx}",
                    "kind": "paragraph",
                    "mode": "append_colon",
                    "para": p_idx,
                    "label": m.group(1).strip(),
                    "current_text": ptxt,
                }
            )

    return {
        "table_count": len(tables),
        "fillable_slot_count": len(slots),
        "slots": slots,
        "checkboxes": checkboxes,
    }


def detect_form_slots(docx_path: Path) -> dict[str, Any]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_root, _ = parse_xml(zf.read("word/document.xml"))
    return detect_form_slots_from_root(doc_root)


def _sample_rpr_from_cell(
    tc: ET.Element,
    fallback_tc: ET.Element | None = None,
    *,
    strip_bold: bool = False,
) -> ET.Element | None:
    """Clone formatting rPr from cell (or adjacent label cell, explicitly disabling bold when requested)."""
    def _clean(el: ET.Element, force_unbold: bool) -> ET.Element:
        cloned = copy.deepcopy(el)
        if force_unbold:
            remove_children(cloned, ["w:b", "w:bCs"])
            cloned.append(make_el("w:b", {"w:val": "0"}))
            cloned.append(make_el("w:bCs", {"w:val": "0"}))
            sort_children(cloned, RPR_ORDER)
        return cloned

    rpr = tc.find(".//w:r/w:rPr", NS)
    if rpr is not None:
        return _clean(rpr, strip_bold)
    prpr = tc.find(".//w:p/w:pPr/w:rPr", NS)
    if prpr is not None:
        return _clean(prpr, strip_bold)
    if fallback_tc is not None:
        fb = fallback_tc.find(".//w:r/w:rPr", NS)
        if fb is not None:
            return _clean(fb, True)
    if strip_bold:
        return _clean(make_el("w:rPr"), True)
    return None


def _make_formatted_para(text: str, template_ppr: ET.Element | None, template_rpr: ET.Element | None) -> ET.Element:
    p = make_el("w:p")
    if template_ppr is not None:
        ppr = copy.deepcopy(template_ppr)
        sort_children(ppr, PPR_ORDER)
        p.append(ppr)
    r = make_el("w:r")
    if template_rpr is not None:
        r.append(copy.deepcopy(template_rpr))
    r.append(make_el("w:t", {"xml:space": "preserve"}, text))
    p.append(r)
    return p


def _normalize_lines(value: Any) -> list[str]:
    if isinstance(value, list):
        return [str(v) for v in value]
    text = str(value)
    return text.splitlines() if "\n" in text else [text]


def _toggle_checkboxes_in_root(doc_root: ET.Element, cb_map: dict[str, bool]) -> int:
    updated = 0
    for p in doc_root.findall(".//w:p", NS):
        runs = p.findall("w:r", NS)
        for label_key, checked in cb_map.items():
            target_sym = "☑" if checked else "☐"
            pat = re.compile(r"([☐□☑■])(\s*" + re.escape(label_key) + r")")
            # Try single-run match first
            done_in_para = False
            for r in runs:
                for t in r.findall("w:t", NS):
                    if t.text and pat.search(t.text):
                        t.text = pat.sub(target_sym + r"\2", t.text)
                        t.set(qn("xml:space"), "preserve")
                        updated += 1
                        done_in_para = True
                        break
                if done_in_para:
                    break
            if done_in_para:
                continue
            # Cross-run fallback
            full = "".join(p.itertext())
            if pat.search(full):
                new_full = pat.sub(target_sym + r"\2", full)
                t_els = p.findall(".//w:t", NS)
                if t_els:
                    t_els[0].text = new_full
                    t_els[0].set(qn("xml:space"), "preserve")
                    for extra in t_els[1:]:
                        extra.text = ""
                    updated += 1
    return updated


def fill_blank_form(in_docx: Path, fill_spec: dict[str, Any], out_docx: Path) -> dict[str, Any]:
    """Fill a blank institutional .docx form preserving all original borders, merges, and fonts."""
    by_slot: dict[str, Any] = dict(fill_spec.get("by_slot", {}))
    by_label: dict[str, Any] = dict(fill_spec.get("by_label", {}))
    checkbox_map: dict[str, bool] = {str(k): bool(v) for k, v in fill_spec.get("checkboxes", {}).items()}

    with zipfile.ZipFile(in_docx, "r") as zin:
        doc_root, doc_ns = parse_xml(zin.read("word/document.xml"))
        detected = detect_form_slots_from_root(doc_root)
        slots = detected["slots"]
        slot_ids = {s["slot_id"] for s in slots}

        # Accept flat top-level keys seamlessly
        for k, v in fill_spec.items():
            if k in ("by_slot", "by_label", "checkboxes"):
                continue
            if k in slot_ids:
                by_slot[k] = v
            else:
                by_label[k] = v

        body = doc_root.find("w:body", NS)
        tables = [el for el in list(body) if el.tag == qn("w:tbl")]
        paras = [el for el in list(body) if el.tag == qn("w:p")]
        grids = [_build_virtual_table_grid(tbl) for tbl in tables]

        # Build resolved slot -> value map
        resolved: dict[str, Any] = dict(by_slot)
        matched_labels: set[str] = set()
        for lbl_key, val in by_label.items():
            norm_k = _norm_label(lbl_key)
            # 1. Exact normalized label match
            exact_hits = [s for s in slots if _norm_label(s["label"]) == norm_k and s["slot_id"] not in resolved]
            # 2. Substring fallback
            if not exact_hits:
                exact_hits = [
                    s
                    for s in slots
                    if (norm_k in _norm_label(s["label"]) or _norm_label(s["label"]) in norm_k)
                    and s["slot_id"] not in resolved
                ]
            if exact_hits:
                resolved[exact_hits[0]["slot_id"]] = val
                matched_labels.add(lbl_key)

        unmatched = [k for k in by_label if k not in matched_labels]
        slot_by_id = {s["slot_id"]: s for s in slots}
        filled_count = 0

        for sid, val in resolved.items():
            slot = slot_by_id.get(sid)
            if slot is None:
                unmatched.append(sid)
                continue
            lines = _normalize_lines(val)

            if slot["kind"] == "table_cell":
                grid = grids[slot["table"]]
                r_idx, c_idx = slot["row"], slot["col"]
                tc = grid[r_idx][c_idx]["tc"]
                fallback_tc = grid[r_idx][c_idx - 1]["tc"] if c_idx > 0 else None
                existing_paras = tc.findall("w:p", NS)
                base_ppr = existing_paras[0].find("w:pPr", NS) if existing_paras else None
                base_rpr = _sample_rpr_from_cell(
                    tc,
                    fallback_tc,
                    strip_bold=(slot["mode"] == "append_after_label"),
                )

                if slot["mode"] == "append_after_label":
                    # Preserve first paragraph (label), replace blank trailing paragraphs
                    for extra_p in existing_paras[1:]:
                        txt_ep = "".join(extra_p.itertext()).strip()
                        if _is_blank_or_placeholder(txt_ep):
                            tc.remove(extra_p)
                    insert_idx = list(tc).index(existing_paras[0]) + 1 if existing_paras else len(list(tc))
                    for offset, line in enumerate(lines):
                        tc.insert(insert_idx + offset, _make_formatted_para(line, base_ppr, base_rpr))
                else:
                    # Replace cell paragraphs while keeping tcPr untouched
                    for ep in existing_paras:
                        tc.remove(ep)
                    for line in lines:
                        tc.append(_make_formatted_para(line, base_ppr, base_rpr))
                filled_count += 1

            elif slot["kind"] == "paragraph":
                p = paras[slot["para"]]
                lbl = slot["label"]
                sep = "：" if "：" in "".join(p.itertext()) else ": "
                new_text = f"{lbl}{sep}{lines[0]}"
                t_els = p.findall(".//w:t", NS)
                if t_els:
                    t_els[0].text = new_text
                    t_els[0].set(qn("xml:space"), "preserve")
                    for extra_t in t_els[1:]:
                        extra_t.text = ""
                else:
                    r = make_el("w:r")
                    r.append(make_el("w:t", {"xml:space": "preserve"}, new_text))
                    p.append(r)
                filled_count += 1

        cb_updated = _toggle_checkboxes_in_root(doc_root, checkbox_map) if checkbox_map else 0

        # Strip w:dirty attributes for zero-popup export hygiene
        dirty_attr = qn("w:dirty")
        for fld in doc_root.findall(f".//{{{W_NS}}}fldChar"):
            fld.attrib.pop(dirty_attr, None)

        new_doc_bytes = serialize_xml(doc_root, doc_ns)
        out_docx.parent.mkdir(parents=True, exist_ok=True)
        tmp_out = out_docx.with_suffix(".form_tmp.docx")
        with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "word/document.xml":
                    zout.writestr(item, new_doc_bytes)
                else:
                    zout.writestr(item, zin.read(item.filename))
        tmp_out.replace(out_docx)

    return {
        "out_docx": str(out_docx),
        "filled_slots": filled_count,
        "checkboxes_updated": cb_updated,
        "unmatched_keys": unmatched,
    }


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Fill a blank institutional .docx form without Jinja2 tags.")
    ap.add_argument("form_docx", type=Path, help="Input blank .docx form.")
    ap.add_argument("--data", "--data-json", dest="data_json", type=Path, required=True, help="JSON slot/label values.")
    ap.add_argument("--out", type=Path, required=True, help="Output filled .docx path.")
    ap.add_argument("--json", action="store_true", dest="as_json")
    args = ap.parse_args(argv)

    spec = json.loads(args.data_json.read_text(encoding="utf-8"))
    res = fill_blank_form(args.form_docx.resolve(), spec, args.out.resolve())
    if args.as_json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(
            f"[OK] Filled blank form: {res['out_docx']} "
            f"(slots={res['filled_slots']}, checkboxes={res['checkboxes_updated']})"
        )
        if res["unmatched_keys"]:
            print(f"[WARN] Unmatched keys: {res['unmatched_keys']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
