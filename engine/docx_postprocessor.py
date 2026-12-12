"""Deep OOXML post-processor for generated .docx files.

Ensures:
1. Faithful Windows 11 Chinese & Latin font preservation (w:eastAsia + w:ascii + w:hAnsi) with zero PDF subset prefixes,
   and safe handling of Wingdings/Symbol glyphs so checkboxes/symbols never render as boxes.
2. Zero garbled PUA bullets / control chars / mojibake.
3. Cross-run CJK space cleanup preserving English typographic spacing and symmetric CJK/Latin spacing.
4. Preservation of intended line breaks (splitting pdf2docx hard line breaks into clean native paragraphs
   while only unwrapping true mid-phrase wraps) and conservative paragraph merging that protects label/header lines.
5. Removal of redundant empty spacer paragraphs while strictly preserving required separators between adjacent tables.
6. Clean table cell formatting and padding.
"""

from __future__ import annotations

import copy
import re
from typing import List, Optional, Tuple

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from text_cleaner import (
    CJK_UNIT_CHARS,
    clean_cjk_spaces,
    clean_symbol_font_name,
    ends_with_sentence_punct,
    is_cjk_char,
    is_symbol_font,
    looks_like_heading_or_list,
    looks_like_label_line,
    map_symbol_font_text,
    normalize_ea_and_latin_fonts,
    sanitize_text_chars,
    should_drop_cjk_punct_space,
    should_drop_space_around_digit_unit,
    visual_width,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _p_has_visual_content(p_elem) -> bool:
    """Return True if paragraph contains drawings, images, page breaks, or section properties."""
    if p_elem.find(f".//{{{W_NS}}}drawing") is not None:
        return True
    if p_elem.find(f".//{{{W_NS}}}pict") is not None:
        return True
    if p_elem.find(f".//{{{W_NS}}}object") is not None:
        return True
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
        return True
    for br in p_elem.findall(f".//{{{W_NS}}}br"):
        if br.get(qn("w:type")) in ("page", "column"):
            return True
    return False


def _get_p_text(p_elem) -> str:
    parts: List[str] = []
    for t in p_elem.findall(f".//{{{W_NS}}}t"):
        if t.text:
            parts.append(t.text)
    return "".join(parts)


def _get_p_alignment(p_elem) -> str:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is not None:
        jc = pPr.find(qn("w:jc"))
        if jc is not None:
            return jc.get(qn("w:val")) or "left"
    return "left"


def _get_p_first_line_indent_twips(p_elem) -> int:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is not None:
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            fl = ind.get(qn("w:firstLine"))
            if fl and fl.lstrip("-").isdigit():
                return int(fl)
    return 0


def _get_p_spacing_twips(p_elem) -> Tuple[int, int]:
    """Return (space_before_twips, space_after_twips)."""
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        return (0, 0)
    sp = pPr.find(qn("w:spacing"))
    if sp is None:
        return (0, 0)
    b_raw = sp.get(qn("w:before")) or "0"
    a_raw = sp.get(qn("w:after")) or "0"
    before = int(b_raw) if b_raw.lstrip("-").isdigit() else 0
    after = int(a_raw) if a_raw.lstrip("-").isdigit() else 0
    return (max(0, before), max(0, after))


def _get_run_font_size_half_pt(r_elem) -> Optional[int]:
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is not None:
        sz = rPr.find(qn("w:sz"))
        if sz is not None:
            v = sz.get(qn("w:val"))
            if v and v.isdigit():
                return int(v)
    return None


def _run_is_bold(r_elem) -> bool:
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is not None:
        b = rPr.find(qn("w:b"))
        if b is not None and b.get(qn("w:val")) not in ("0", "false"):
            return True
    return False


def _run_uses_preserved_symbol_font(r_elem) -> bool:
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is None:
        return False
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        return False
    f = rFonts.get(qn("w:ascii")) or rFonts.get(qn("w:hAnsi")) or ""
    return is_symbol_font(f)


def _get_p_dominant_font_size_half_pt(p_elem) -> Optional[int]:
    """Return dominant font size in half-points (e.g. 21 = 10.5pt) or None."""
    counts: dict[int, int] = {}
    for r in p_elem.findall(qn("w:r")):
        txt = "".join(t.text or "" for t in r.findall(qn("w:t"))).strip()
        if not txt:
            continue
        sz_val = _get_run_font_size_half_pt(r)
        if sz_val is not None:
            counts[sz_val] = counts.get(sz_val, 0) + len(txt)
    if not counts:
        return None
    return max(counts.items(), key=lambda kv: kv[1])[0]


def _p_is_bold(p_elem) -> bool:
    bold_chars = 0
    total_chars = 0
    for r in p_elem.findall(qn("w:r")):
        txt = "".join(t.text or "" for t in r.findall(qn("w:t"))).strip()
        if not txt:
            continue
        total_chars += len(txt)
        if _run_is_bold(r):
            bold_chars += len(txt)
    return total_chars > 0 and bold_chars >= total_chars * 0.8


def _fix_run_fonts(p_elem) -> None:
    """Preserve real Chinese & Latin fonts, handle Wingdings/Symbol safely, and strip PDF subset prefixes."""
    for r in p_elem.findall(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r.insert(0, rPr)
        rFonts = rPr.find(qn("w:rFonts"))
        raw_ea = rFonts.get(qn("w:eastAsia")) if rFonts is not None else None
        raw_ascii = rFonts.get(qn("w:ascii")) if rFonts is not None else None
        raw_hansi = rFonts.get(qn("w:hAnsi")) if rFonts is not None else None
        raw_latin = raw_ascii or raw_hansi

        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)

        # Symbol / Wingdings / Webdings font handling: never clobber unmapped glyphs to Calibri!
        sym_candidate = raw_latin if is_symbol_font(raw_latin) else (raw_ea if is_symbol_font(raw_ea) else None)
        if sym_candidate:
            sym_clean = clean_symbol_font_name(sym_candidate)
            t_nodes = r.findall(qn("w:t"))
            all_mapped = True
            mapped_texts: List[str] = []
            for t in t_nodes:
                if t.text:
                    mt, ok = map_symbol_font_text(t.text, sym_clean)
                    mapped_texts.append(mt)
                    if not ok:
                        all_mapped = False
                else:
                    mapped_texts.append("")
            if all_mapped and any(mapped_texts):
                for t, mt in zip(t_nodes, mapped_texts):
                    t.text = mt
                    if mt.startswith(" ") or mt.endswith(" "):
                        t.set(qn("xml:space"), "preserve")
                rFonts.set(qn("w:eastAsia"), "微软雅黑")
                rFonts.set(qn("w:ascii"), "Segoe UI Symbol")
                rFonts.set(qn("w:hAnsi"), "Segoe UI Symbol")
                rFonts.set(qn("w:cs"), "Segoe UI Symbol")
            else:
                # Preserve exact cleaned symbol font so Word renders Wingdings/Symbol glyphs natively
                rFonts.set(qn("w:ascii"), sym_clean)
                rFonts.set(qn("w:hAnsi"), sym_clean)
                rFonts.set(qn("w:cs"), sym_clean)
                rFonts.set(qn("w:eastAsia"), sym_clean)
            continue

        ea_font, latin_font = normalize_ea_and_latin_fonts(raw_ea, raw_latin)
        rFonts.set(qn("w:eastAsia"), ea_font)
        rFonts.set(qn("w:ascii"), latin_font)
        rFonts.set(qn("w:hAnsi"), latin_font)
        rFonts.set(qn("w:cs"), latin_font)


def _should_unwrap_soft_break(
    prev_line_text: str,
    next_line_text: str,
    prev_sz: Optional[int],
    next_sz: Optional[int],
    prev_bold: bool,
    next_bold: bool,
    is_table_cell: bool,
) -> bool:
    """Decide whether a soft <w:br/> is a spurious wrap vs an intended line break."""
    a = prev_line_text.strip()
    b = next_line_text.strip()
    if not a or not b:
        return True

    # Never collapse across font size or weight changes (e.g. title -> body line)
    if prev_sz is not None and next_sz is not None and abs(prev_sz - next_sz) > 2:
        return False
    if prev_bold != next_bold:
        return False

    # Never collapse if prev line ended a sentence/clause or next line begins heading/list/label
    if ends_with_sentence_punct(a):
        return False
    if looks_like_heading_or_list(b) or looks_like_label_line(b):
        return False
    if looks_like_label_line(a):
        return False

    if is_table_cell:
        # Narrow table cells often wrap a single item/model string with <w:br/>
        # (e.g. "AMD Ryzen 7\n主流 CPU 八核十六线程")
        return True

    # In body paragraphs, pdf2docx only inserts <w:br/> when a line ended early (free space > 12% or narrow block).
    # Treat as a real line break UNLESS prev line is genuinely full-width prose AND next line starts with a
    # long unbreakable ASCII token/URL that explains the early wrap.
    if visual_width(a) < 56:
        return False
    first_tok_m = re.match(r"^([A-Za-z0-9._:/\-+]{10,})", b)
    return bool(first_tok_m)


def _segment_runs_by_soft_breaks(p_elem) -> List[List]:
    """Split a paragraph's run children into line segments separated by soft <w:br/> elements.

    Each returned segment is a list of cloned <w:r> (or non-run inline) elements.
    """
    segments: List[List] = [[]]
    for child in list(p_elem):
        if child.tag == qn("w:pPr"):
            continue
        if child.tag != qn("w:r"):
            segments[-1].append(copy.deepcopy(child))
            continue

        rPr = child.find(qn("w:rPr"))
        # Walk child elements of <w:r>, splitting whenever a soft <w:br/> occurs
        curr_r = None
        for sub in list(child):
            if sub.tag == qn("w:rPr"):
                continue
            if sub.tag == qn("w:br") and sub.get(qn("w:type")) not in ("page", "column"):
                if curr_r is not None:
                    segments[-1].append(curr_r)
                    curr_r = None
                segments.append([])
                continue
            if curr_r is None:
                curr_r = OxmlElement("w:r")
                if rPr is not None:
                    curr_r.append(copy.deepcopy(rPr))
            curr_r.append(copy.deepcopy(sub))
        if curr_r is not None:
            segments[-1].append(curr_r)

    return segments


def _segment_metrics(seg_nodes: List) -> Tuple[str, Optional[int], bool]:
    """Extract (text, dominant_half_pt, is_bold) for a list of inline nodes."""
    texts: List[str] = []
    sz_counts: dict[int, int] = {}
    bold_chars = 0
    total_chars = 0
    for node in seg_nodes:
        if node.tag == qn("w:r"):
            txt = "".join(t.text or "" for t in node.findall(qn("w:t")))
            texts.append(txt)
            stripped = txt.strip()
            if stripped:
                total_chars += len(stripped)
                sz = _get_run_font_size_half_pt(node)
                if sz is not None:
                    sz_counts[sz] = sz_counts.get(sz, 0) + len(stripped)
                if _run_is_bold(node):
                    bold_chars += len(stripped)
        else:
            texts.append("".join(t.text or "" for t in node.findall(f".//{{{W_NS}}}t")))
    dom_sz = max(sz_counts.items(), key=lambda kv: kv[1])[0] if sz_counts else None
    is_bold = total_chars > 0 and bold_chars >= total_chars * 0.8
    return ("".join(texts), dom_sz, is_bold)


def _split_merged_heading_prefix(p_elem) -> List:
    """Split a paragraph when pdf2docx fused a large bold heading directly onto smaller regular body runs."""
    if _p_has_visual_content(p_elem):
        return [p_elem]
    runs = p_elem.findall(qn("w:r"))
    if len(runs) < 2:
        return [p_elem]

    # Collect non-empty runs with (index_in_p, text, sz, bold)
    children = list(p_elem)
    run_info: List[Tuple[int, str, Optional[int], bool]] = []
    for idx, ch in enumerate(children):
        if ch.tag != qn("w:r"):
            continue
        txt = "".join(t.text or "" for t in ch.findall(qn("w:t")))
        if not txt.strip():
            continue
        run_info.append((idx, txt, _get_run_font_size_half_pt(ch), _run_is_bold(ch)))

    if len(run_info) < 2:
        return [p_elem]

    first_sz = run_info[0][2]
    first_bold = run_info[0][3]
    if first_sz is None or not first_bold or first_sz < 26:  # >= 13pt bold heading
        return [p_elem]

    # Find first run where font size drops significantly (>= 2pt = 4 half-pts) and bold ends
    split_child_idx: Optional[int] = None
    heading_parts: List[str] = []
    for child_idx, txt, sz, is_b in run_info:
        if sz is not None and abs(sz - first_sz) <= 2 and is_b:
            heading_parts.append(txt)
        elif sz is not None and (first_sz - sz) >= 4 and not is_b:
            split_child_idx = child_idx
            break
        else:
            return [p_elem]

    if split_child_idx is None:
        return [p_elem]

    heading_txt = "".join(heading_parts).strip()
    # Skip drop-caps (< 4 chars) or inline bold label prefixes ending with colon/comma
    if len(heading_txt) < 4 or heading_txt.endswith(("：", ":", "，", ",")):
        return [p_elem]

    parent = p_elem.getparent()
    if parent is None:
        return [p_elem]

    orig_pPr = p_elem.find(qn("w:pPr"))
    p_head = OxmlElement("w:p")
    p_body = OxmlElement("w:p")
    if orig_pPr is not None:
        h_pPr = copy.deepcopy(orig_pPr)
        sp_sect = h_pPr.find(qn("w:sectPr"))
        if sp_sect is not None:
            h_pPr.remove(sp_sect)
        p_head.append(h_pPr)
        b_pPr = copy.deepcopy(orig_pPr)
        b_sp = b_pPr.find(qn("w:spacing"))
        if b_sp is not None:
            b_sp.set(qn("w:before"), "120")
            if b_sp.get(qn("w:lineRule")) == "exact":
                b_sp.attrib.pop(qn("w:line"), None)
                b_sp.attrib.pop(qn("w:lineRule"), None)
        p_body.append(b_pPr)

    for idx, ch in enumerate(children):
        if ch.tag == qn("w:pPr"):
            continue
        if idx < split_child_idx:
            p_head.append(copy.deepcopy(ch))
        else:
            p_body.append(copy.deepcopy(ch))

    p_elem.addprevious(p_head)
    p_elem.addprevious(p_body)
    parent.remove(p_elem)
    return [p_head, p_body]


def _handle_soft_line_breaks_in_paragraph(p_elem, is_table_cell: bool = False) -> List:
    """Process soft <w:br/> inside p_elem.

    - Spurious mid-phrase wraps (e.g. inside narrow table cells) are unwrapped cleanly.
    - Intended line breaks (e.g. contract headers, short lines, font changes, labels) are split
      into separate clean native <w:p> paragraphs (eliminating soft breaks without collapsing lines).

    Returns the list of resulting <w:p> elements (either [p_elem] or multiple split <w:p>s).
    """
    has_soft_br = any(
        br.get(qn("w:type")) not in ("page", "column")
        for br in p_elem.findall(f".//{{{W_NS}}}br")
    )
    if not has_soft_br:
        return [p_elem]

    segments = _segment_runs_by_soft_breaks(p_elem)
    if len(segments) <= 1:
        return [p_elem]

    # Decide which consecutive segments should be unwrapped together vs split into distinct <w:p>s
    groups: List[List] = [segments[0]]
    for nxt_seg in segments[1:]:
        prev_txt, prev_sz, prev_bold = _segment_metrics(groups[-1])
        next_txt, next_sz, next_bold = _segment_metrics(nxt_seg)
        if _should_unwrap_soft_break(
            prev_txt, next_txt, prev_sz, next_sz, prev_bold, next_bold, is_table_cell=is_table_cell
        ):
            # Join inline cleanly, inserting a single ASCII space if needed between alnum tokens
            a = prev_txt.rstrip()
            b = next_txt.lstrip()
            already_spaced = (bool(prev_txt) and prev_txt[-1].isspace()) or (
                bool(next_txt) and next_txt[0].isspace()
            )
            need_space = (
                not already_spaced
                and bool(a)
                and bool(b)
                and a[-1].isascii()
                and a[-1].isalnum()
                and b[0].isascii()
                and b[0].isalnum()
            )
            if need_space:
                sp_r = OxmlElement("w:r")
                sp_t = OxmlElement("w:t")
                sp_t.set(qn("xml:space"), "preserve")
                sp_t.text = " "
                sp_r.append(sp_t)
                groups[-1].append(sp_r)
            groups[-1].extend(nxt_seg)
        else:
            groups.append(nxt_seg)

    # Filter completely empty groups unless every group is empty
    non_empty_groups = [
        g for g in groups if _segment_metrics(g)[0].strip() or any(
            n.find(f".//{{{W_NS}}}drawing") is not None or n.find(f".//{{{W_NS}}}pict") is not None
            for n in g
        )
    ]
    if not non_empty_groups:
        non_empty_groups = [groups[0]]

    orig_pPr = p_elem.find(qn("w:pPr"))
    orig_max_sz = max(
        (sz for sz in (_segment_metrics(g)[1] for g in non_empty_groups) if sz is not None),
        default=None,
    )

    def _build_p_from_group(nodes: List, is_first: bool, is_last: bool):
        new_p = OxmlElement("w:p")
        if orig_pPr is not None:
            pPr_copy = copy.deepcopy(orig_pPr)
            # Only keep sectPr on the last paragraph
            if not is_last:
                sp_sect = pPr_copy.find(qn("w:sectPr"))
                if sp_sect is not None:
                    pPr_copy.remove(sp_sect)
            spacing = pPr_copy.find(qn("w:spacing"))
            if spacing is not None and len(non_empty_groups) > 1:
                if not is_first:
                    spacing.set(qn("w:before"), "0")
                if not is_last:
                    spacing.set(qn("w:after"), "60")
                # If exact line spacing was sized for a larger title line, relax it on smaller split lines
                _, g_sz, _ = _segment_metrics(nodes)
                if (
                    spacing.get(qn("w:lineRule")) == "exact"
                    and orig_max_sz is not None
                    and g_sz is not None
                    and abs(orig_max_sz - g_sz) > 2
                ):
                    spacing.attrib.pop(qn("w:line"), None)
                    spacing.attrib.pop(qn("w:lineRule"), None)
            # Continuation split paragraphs shouldn't inherit a single-line firstLine indent blindly unless first
            if not is_first:
                ind = pPr_copy.find(qn("w:ind"))
                if ind is not None and ind.get(qn("w:firstLine")):
                    ind.attrib.pop(qn("w:firstLine"), None)
            new_p.append(pPr_copy)
        for n in nodes:
            new_p.append(n)
        return new_p

    if len(non_empty_groups) == 1:
        # Rebuild p_elem in-place
        for child in list(p_elem):
            if child.tag != qn("w:pPr"):
                p_elem.remove(child)
        for n in non_empty_groups[0]:
            p_elem.append(n)
        return [p_elem]

    parent = p_elem.getparent()
    if parent is None:
        return [p_elem]

    created: List = []
    for idx, grp in enumerate(non_empty_groups):
        np_el = _build_p_from_group(grp, is_first=(idx == 0), is_last=(idx == len(non_empty_groups) - 1))
        p_elem.addprevious(np_el)
        created.append(np_el)
    parent.remove(p_elem)
    return created


def _convert_leading_tab_to_indent(p_elem) -> None:
    """Convert a leading <w:tab/> used by pdf2docx as fake paragraph indent into clean w:ind firstLine."""
    if _p_has_visual_content(p_elem):
        return
    runs = p_elem.findall(qn("w:r"))
    if not runs:
        return
    leading_tabs = []
    for r in runs:
        stop = False
        for child in list(r):
            if child.tag == qn("w:tab"):
                leading_tabs.append(child)
            elif child.tag == qn("w:t") and (child.text or "").strip():
                stop = True
                break
            elif child.tag in (qn("w:drawing"), qn("w:pict"), qn("w:br")):
                stop = True
                break
        if stop:
            break
    if not leading_tabs:
        return
    for tab in leading_tabs:
        parent = tab.getparent()
        if parent is not None:
            parent.remove(tab)
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    if not ind.get(qn("w:firstLine")):
        ind.set(qn("w:firstLine"), "420")


def _clean_paragraph_runs_cjk(p_elem, clean_spaces: bool = True) -> None:
    """Clean text across all runs of a paragraph while preserving per-run styling & symbol fonts."""
    if clean_spaces:
        _convert_leading_tab_to_indent(p_elem)

    # Collect <w:t> nodes together with whether their parent run uses a preserved symbol font
    t_entries: List[Tuple[object, bool]] = []
    for r in p_elem.findall(qn("w:r")):
        is_sym = _run_uses_preserved_symbol_font(r)
        for t in r.findall(qn("w:t")):
            t_entries.append((t, is_sym))
    if not t_entries:
        return

    # 1. Sanitize each individual <w:t> (never mangle runs using a preserved symbol font!)
    for t, is_sym in t_entries:
        if t.text:
            if is_sym:
                s = sanitize_text_chars(t.text, preserve_pua=True)
            else:
                s = sanitize_text_chars(t.text)
                if clean_spaces:
                    s = clean_cjk_spaces(s, is_ocr=False, strip_edges=False)
            t.text = s
            if s.startswith(" ") or s.endswith(" "):
                t.set(qn("xml:space"), "preserve")

    if not clean_spaces:
        return

    t_elems = [t for t, _ in t_entries]
    sym_flags = [is_sym for _, is_sym in t_entries]

    # 2. Cross-run boundary cleanup
    non_empty_indices = [i for i, t in enumerate(t_elems) if t.text]
    for pos_idx, i in enumerate(non_empty_indices):
        if sym_flags[i]:
            continue
        txt = t_elems[i].text or ""
        if txt.strip(" \t") == "" and "\u3000" not in txt:
            prev_ch = ""
            next_ch = ""
            prev_ends_space = False
            next_starts_space = False
            for j in range(pos_idx - 1, -1, -1):
                raw_pt = t_elems[non_empty_indices[j]].text or ""
                if not raw_pt:
                    continue
                if raw_pt.strip(" \t") == "" and "\u3000" not in raw_pt:
                    prev_ends_space = True
                    continue
                prev_ends_space = prev_ends_space or raw_pt[-1] in (" ", "\t")
                prev_ch = raw_pt.rstrip(" \t")[-1]
                break
            for j in range(pos_idx + 1, len(non_empty_indices)):
                raw_nt = t_elems[non_empty_indices[j]].text or ""
                if not raw_nt:
                    continue
                if raw_nt.strip(" \t") == "" and "\u3000" not in raw_nt:
                    next_starts_space = True
                    continue
                next_starts_space = next_starts_space or raw_nt[0] in (" ", "\t")
                next_ch = raw_nt.lstrip(" \t")[0]
                break
            if (
                prev_ends_space
                or next_starts_space
                or not prev_ch
                or not next_ch
                or should_drop_cjk_punct_space(prev_ch, next_ch)
            ):
                t_elems[i].text = ""
            else:
                t_elems[i].text = " "

    # Next trim trailing/leading spaces on adjacent runs across CJK boundaries
    active_pairs = [(t, sym) for t, sym in zip(t_elems, sym_flags) if t.text]
    for idx in range(len(active_pairs) - 1):
        a, a_sym = active_pairs[idx]
        b, b_sym = active_pairs[idx + 1]
        if a_sym or b_sym:
            continue
        at = a.text or ""
        bt = b.text or ""
        if not at or not bt:
            continue
        if at.endswith((" ", "\t")) or bt.startswith((" ", "\t")):
            a_trimmed = at.rstrip(" \t")
            b_trimmed = bt.lstrip(" \t")
            if not a_trimmed or not b_trimmed:
                continue
            prev_ch = a_trimmed[-1]
            next_ch = b_trimmed[0]
            drop_space = False
            if should_drop_cjk_punct_space(prev_ch, next_ch):
                drop_space = True
            elif prev_ch.isdigit() and next_ch in CJK_UNIT_CHARS:
                prefix_all = "".join((pair[0].text or "") for pair in active_pairs[: idx + 1]).rstrip(" \t")
                suffix_all = b_trimmed + "".join((pair[0].text or "") for pair in active_pairs[idx + 2 :])
                combined = prefix_all + " " + suffix_all
                if should_drop_space_around_digit_unit(combined, len(prefix_all), len(prefix_all) + 1):
                    drop_space = True
            elif prev_ch in "第共约占达至从为于较比超逾含每近仅" and next_ch.isdigit():
                drop_space = True
            elif prev_ch.isascii() and (prev_ch.isalnum() or prev_ch == "%") and is_cjk_char(next_ch):
                prefix_all = "".join((pair[0].text or "") for pair in active_pairs[: idx + 1]).rstrip(" \t")
                m_tail = re.search(r"([A-Za-z0-9][A-Za-z0-9._+/:\- ]{0,32}[A-Za-z0-9%]|[A-Za-z0-9])$", prefix_all)
                if m_tail:
                    before_pos = m_tail.start() - 1
                    if before_pos >= 0 and is_cjk_char(prefix_all[before_pos]):
                        before_ch = prefix_all[before_pos]
                        if not (before_ch in "图表附" and m_tail.group(0).isdigit()):
                            drop_space = True
            if drop_space:
                a.text = a_trimmed
                b.text = b_trimmed
            elif at.endswith((" ", "\t")) and bt.startswith((" ", "\t")):
                b.text = b_trimmed

    # 3. Strip leading/trailing ASCII spaces (preserving intentional internal U+3000)
    active = [t for t, sym in zip(t_elems, sym_flags) if t.text and not sym]
    if active:
        active[0].text = (active[0].text or "").lstrip(" \t")
        active[-1].text = (active[-1].text or "").rstrip(" \t")

    for t in t_elems:
        if t.text and (t.text.startswith(" ") or t.text.endswith(" ")):
            t.set(qn("xml:space"), "preserve")


def _can_merge_paragraphs(p1, p2) -> bool:
    """Decide conservatively whether p2 is an erroneously split continuation of p1."""
    if _p_has_visual_content(p1) or _p_has_visual_content(p2):
        return False

    t1 = _get_p_text(p1).strip()
    t2 = _get_p_text(p2).strip()
    if not t1 or not t2:
        return False

    # Do not merge if p1 already ends with clear sentence-ending punctuation or colon
    if ends_with_sentence_punct(t1):
        return False

    # Do not merge if p2 starts with a heading, numbered list, bullet, or metadata/form label line
    if looks_like_heading_or_list(t2) or looks_like_label_line(t2):
        return False

    # Do not merge a standalone label line (e.g. "甲方（委托方）：...有限公司") with the next paragraph
    if looks_like_label_line(t1) and (visual_width(t1) < 64 or not any(ch in t1 for ch in "，,；;")):
        return False

    # Do not merge centered/right-aligned lines (titles, dates, captions)
    al1 = _get_p_alignment(p1)
    al2 = _get_p_alignment(p2)
    if al1 in ("center", "right") or al2 in ("center", "right"):
        return False

    # Do not merge if p2 explicitly starts with a first-line indent (new paragraph!)
    if _get_p_first_line_indent_twips(p2) >= 240:
        return False

    # Do not merge if PDF had explicit vertical paragraph spacing between p1 and p2 (>= 6pt = 120 twips)
    _, sa1 = _get_p_spacing_twips(p1)
    sb2, _ = _get_p_spacing_twips(p2)
    if sa1 + sb2 >= 120:
        return False

    # Do not merge bold headings into body text
    if _p_is_bold(p1) != _p_is_bold(p2):
        return False

    # Font sizes must match closely (within 1pt = 2 half-pts)
    s1 = _get_p_dominant_font_size_half_pt(p1)
    s2 = _get_p_dominant_font_size_half_pt(p2)
    if s1 is not None and s2 is not None and abs(s1 - s2) > 2:
        return False

    # Short/medium standalone lines (< ~28 CJK chars or < 56 ASCII chars) with no prose clause punctuation
    # should NOT be merged (protects addresses, signatures, form lines, headers, poems)
    if visual_width(t1) < 56 and not any(ch in t1 for ch in "，,；;"):
        return False

    return True


def _merge_p2_into_p1(p1, p2) -> None:
    """Append all runs of p2 into p1 with smart CJK/Latin boundary handling."""
    raw1 = _get_p_text(p1)
    raw2 = _get_p_text(p2)
    t1 = raw1.rstrip()
    t2 = raw2.lstrip()
    already_spaced = (bool(raw1) and raw1[-1].isspace()) or (bool(raw2) and raw2[0].isspace())
    need_space = (
        not already_spaced
        and bool(t1)
        and bool(t2)
        and not is_cjk_char(t1[-1])
        and not is_cjk_char(t2[0])
        and t1[-1].isalnum()
        and t2[0].isalnum()
    )
    if need_space:
        spacer = OxmlElement("w:r")
        t_el = OxmlElement("w:t")
        t_el.set(qn("xml:space"), "preserve")
        t_el.text = " "
        spacer.append(t_el)
        p1.append(spacer)

    for child in list(p2):
        if child.tag == qn("w:pPr"):
            continue
        p1.append(child)

    parent = p2.getparent()
    if parent is not None:
        parent.remove(p2)


def _merge_broken_paragraphs_in_container(container, clean_cjk_spacing: bool = True) -> int:
    """Walk direct child elements of body or table cell and merge erroneously split paragraphs."""
    merged_count = 0
    children = list(container)
    i = 0
    while i < len(children) - 1:
        curr = children[i]
        nxt = children[i + 1]
        if curr.tag == qn("w:p") and nxt.tag == qn("w:p") and _can_merge_paragraphs(curr, nxt):
            _merge_p2_into_p1(curr, nxt)
            _clean_paragraph_runs_cjk(curr, clean_spaces=clean_cjk_spacing)
            merged_count += 1
            children.pop(i + 1)
            continue
        i += 1
    return merged_count


def _remove_redundant_empty_paragraphs(container, is_table_cell: bool = False) -> int:
    """Remove empty spacer paragraphs while strictly preserving table-separating paragraphs.

    In Word OOXML, two adjacent <w:tbl> elements with no <w:p> between them are automatically fused
    into one table, so a single compact <w:p> sitting directly between two <w:tbl> elements MUST be kept.
    """
    removed = 0
    children = list(container)
    p_elems = [c for c in children if c.tag == qn("w:p")]

    for elem in children:
        if elem.tag != qn("w:p"):
            continue
        if _p_has_visual_content(elem):
            continue
        if _get_p_text(elem).strip():
            continue
        # In Word OOXML, every <w:tc> (table cell) MUST contain at least one <w:p>
        if is_table_cell and len(p_elems) <= 1:
            continue
        # Preserve the separator paragraph between two back-to-back <w:tbl> elements
        prev_el = elem.getprevious()
        next_el = elem.getnext()
        if prev_el is not None and next_el is not None:
            if prev_el.tag == qn("w:tbl") and next_el.tag == qn("w:tbl"):
                # Keep it compact so it separates the tables cleanly without a tall blank gap
                pPr = elem.find(qn("w:pPr"))
                if pPr is None:
                    pPr = OxmlElement("w:pPr")
                    elem.insert(0, pPr)
                sp = pPr.find(qn("w:spacing"))
                if sp is None:
                    sp = OxmlElement("w:spacing")
                    pPr.append(sp)
                sp.set(qn("w:before"), "0")
                sp.set(qn("w:after"), "0")
                sp.set(qn("w:line"), "120")
                sp.set(qn("w:lineRule"), "exact")
                continue

        parent = elem.getparent()
        if parent is not None:
            parent.remove(elem)
            if elem in p_elems:
                p_elems.remove(elem)
            removed += 1
    return removed


def _polish_table(
    tbl_elem,
    clean_cjk_spacing: bool = True,
    merge_broken_paragraphs: bool = True,
) -> None:
    """Clean cell paragraphs, strip empty trailing lines inside cells, and preserve structure."""
    for tc in tbl_elem.findall(f".//{{{W_NS}}}tc"):
        for p in list(tc.findall(qn("w:p"))):
            _fix_run_fonts(p)
            resulting_ps = (
                _handle_soft_line_breaks_in_paragraph(p, is_table_cell=True)
                if merge_broken_paragraphs
                else [p]
            )
            for rp in resulting_ps:
                _clean_paragraph_runs_cjk(rp, clean_spaces=clean_cjk_spacing)
        if merge_broken_paragraphs:
            _merge_broken_paragraphs_in_container(tc, clean_cjk_spacing=clean_cjk_spacing)
        _remove_redundant_empty_paragraphs(tc, is_table_cell=True)


def postprocess_docx(
    docx_path: str,
    clean_cjk_spacing: bool = True,
    merge_broken_paragraphs: bool = True,
) -> dict:
    """Apply comprehensive OOXML typography, CJK spacing, and paragraph fidelity polish."""
    doc = Document(docx_path)

    # Set clean default Normal style fonts for Windows 11 Word
    try:
        normal = doc.styles["Normal"]
        normal.font.name = "Calibri"
        rPr = normal.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:eastAsia"), "微软雅黑")
        rFonts.set(qn("w:ascii"), "Calibri")
        rFonts.set(qn("w:hAnsi"), "Calibri")
    except Exception:
        pass

    body = doc.element.body

    # 1. Process all top-level paragraphs and tables
    for child in list(body):
        if child.tag == qn("w:p"):
            _fix_run_fonts(child)
            split_ps = _split_merged_heading_prefix(child)
            resulting_ps: List = []
            for sp in split_ps:
                if merge_broken_paragraphs:
                    resulting_ps.extend(_handle_soft_line_breaks_in_paragraph(sp, is_table_cell=False))
                else:
                    resulting_ps.append(sp)
            for rp in resulting_ps:
                _clean_paragraph_runs_cjk(rp, clean_spaces=clean_cjk_spacing)
        elif child.tag == qn("w:tbl"):
            _polish_table(
                child,
                clean_cjk_spacing=clean_cjk_spacing,
                merge_broken_paragraphs=merge_broken_paragraphs,
            )

    # 2. Remove redundant empty spacer paragraphs (preserving separators between adjacent tables!)
    removed_empty = _remove_redundant_empty_paragraphs(body, is_table_cell=False)

    # 3. Conservatively merge erroneously broken paragraphs
    merged_paras = 0
    if merge_broken_paragraphs:
        merged_paras = _merge_broken_paragraphs_in_container(body, clean_cjk_spacing=clean_cjk_spacing)

    # 4. Also clean headers & footers
    for section in doc.sections:
        for hf in (section.header, section.footer):
            if hf is not None and hf._element is not None:
                for p in hf._element.findall(qn("w:p")):
                    _fix_run_fonts(p)
                    _clean_paragraph_runs_cjk(p, clean_spaces=clean_cjk_spacing)

    # Collect stats
    para_count = len([p for p in doc.paragraphs if p.text.strip()])
    table_count = len(doc.tables)
    image_count = len(body.findall(f".//{{{W_NS}}}drawing")) + len(body.findall(f".//{{{W_NS}}}pict"))

    doc.save(docx_path)
    return {
        "paragraphCount": para_count,
        "tableCount": table_count,
        "imageCount": image_count,
        "removedEmptyParagraphs": removed_empty,
        "mergedParagraphs": merged_paras,
    }
