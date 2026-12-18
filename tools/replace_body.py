from __future__ import annotations

import argparse
import re
import sys
from copy import deepcopy
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from tools.config import TitleFields, load_title_fields
from tools.insert_figure import MAX_FIGURE_HEIGHT_EMU, append_cloned_figure
from tools.parse_report import parse_report_md
from tools.paths import assert_not_sample
from tools.screenshot import load_manifest
from tools.toc import insert_word_toc


class ComposeError(Exception):
    pass


@dataclass
class Prototypes:
    figure_p: object | None
    figure_caption_p: object | None
    table: object | None
    table_caption_p: object | None
    body_p: object | None
    dash_p: object | None
    h1_p: object | None
    h1_center_p: object | None
    h2_p: object | None
    body_style: str
    heading_styles: dict[int, str]
    code_p: object | None
    max_width_emu: int


def _p_text(p_elem) -> str:
    return "".join((t.text or "") for t in p_elem.findall(".//" + qn("w:t")))


def _insert_before_sect(document, elem):
    body = document.element.body
    sect = body.find(qn("w:sectPr"))
    if sect is not None:
        sect.addprevious(elem)
    else:
        body.append(elem)
    return elem


def _style_names(document) -> set[str]:
    names = set()
    for style in document.styles:
        if style.name:
            names.add(style.name)
    return names


WP_EXTENT = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"
_MIN_FIGURE_CX = 1_100_000


def _is_toc_line(text: str) -> bool:
    # Leader dots of a TOC line, not ordinary sentences with URLs or versions.
    return "...." in text or bool(re.search(r"\.{5,}", text))


def _p_style_id(p_elem) -> str:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        return ""
    st = pPr.find(qn("w:pStyle"))
    return st.get(qn("w:val")) if st is not None else ""


def _has_jc(p_elem, val: str) -> bool:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        return False
    jc = pPr.find(qn("w:jc"))
    return jc is not None and jc.get(qn("w:val")) == val


def _has_body_metrics(p_elem) -> bool:
    """Justified text with a first-line indent. A later rebuild must clone this, not a plain paragraph."""
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        return False
    jc = pPr.find(qn("w:jc"))
    ind = pPr.find(qn("w:ind"))
    return (
        jc is not None
        and jc.get(qn("w:val")) == "both"
        and ind is not None
        and bool(ind.get(qn("w:firstLine")))
    )


def _drawing_cx(p_elem) -> int:
    ext = p_elem.find(".//" + WP_EXTENT)
    if ext is None or ext.get("cx") is None:
        return 0
    return int(ext.get("cx"))


def collect_prototypes(document, start_elem=None) -> Prototypes:
    body = document.element.body
    children = list(body)
    figure_p = None
    figure_caption_p = None
    table = None
    table_caption_p = None
    body_p = None
    dash_p = None
    h1_p = None
    h1_center_p = None
    h2_p = None
    prev_p = None
    started = start_elem is None
    for child in children:
        if start_elem is not None and child is start_elem:
            started = True
        if not started:
            if child.tag == qn("w:p"):
                prev_p = child
            continue
        if child.tag == qn("w:p"):
            text = _p_text(child).strip()
            if (
                figure_p is None
                and child.find(".//" + qn("w:drawing")) is not None
                and _drawing_cx(child) >= _MIN_FIGURE_CX
            ):
                figure_p = deepcopy(child)
            elif figure_p is not None and figure_caption_p is None and text.startswith("Рисунок"):
                figure_caption_p = deepcopy(child)
            style_id = _p_style_id(child)
            if text.startswith("– ") or text.startswith("— "):
                if dash_p is None:
                    dash_p = deepcopy(child)
                if _has_body_metrics(child) and (body_p is None or not _has_body_metrics(body_p)):
                    body_p = deepcopy(child)
            elif style_id in {"1", "Heading1"} and not _is_toc_line(text):
                if _has_jc(child, "center"):
                    if h1_center_p is None:
                        h1_center_p = deepcopy(child)
                elif h1_p is None:
                    h1_p = deepcopy(child)
            elif style_id in {"2", "Heading2"} and h2_p is None and not _is_toc_line(text):
                h2_p = deepcopy(child)
            elif (
                text
                and child.find(".//" + qn("w:drawing")) is None
                and not text.startswith("Рисунок")
                and not text.startswith("Таблица")
                and style_id not in {"1", "2", "Heading1", "Heading2"}
                and not _is_toc_line(text)
                and (body_p is None or (not _has_body_metrics(body_p) and _has_body_metrics(child)))
            ):
                body_p = deepcopy(child)
            prev_p = child
        elif child.tag == qn("w:tbl") and table is None:
            table = deepcopy(child)
            if prev_p is not None and _p_text(prev_p).strip().startswith("Таблица"):
                table_caption_p = deepcopy(prev_p)
    if figure_p is not None and figure_caption_p is None:
        figure_caption_p = deepcopy(body_p) if body_p is not None else None
    names = _style_names(document)
    heading_styles = {}
    for level, name in ((1, "Heading 1"), (2, "Heading 2"), (3, "Heading 3")):
        if name in names:
            heading_styles[level] = name
    section = document.sections[-1]
    max_width = int(section.page_width - section.left_margin - section.right_margin)
    body_style = "Normal" if "Normal" in names else (document.styles[0].name if document.styles else "Normal")
    return Prototypes(
        figure_p=figure_p,
        figure_caption_p=figure_caption_p,
        table=table,
        table_caption_p=table_caption_p,
        body_p=body_p,
        dash_p=dash_p,
        h1_p=h1_p,
        h1_center_p=h1_center_p,
        h2_p=h2_p,
        body_style=body_style,
        heading_styles=heading_styles,
        code_p=None,
        max_width_emu=max_width,
    )


def _find_body_start(body, title_fields: TitleFields):
    bs = title_fields.body_start
    paras = [c for c in body if c.tag == qn("w:p")]
    if bs.type == "heading_text":
        needle = str(bs.value).strip()
        for p in paras:
            text = _p_text(p).strip()
            if text == needle or text.startswith(needle):
                return p
        raise ComposeError(f"Не найден body_start: {needle}")
    if bs.type == "paragraph_index":
        idx = int(bs.value)
        if idx < 0 or idx >= len(paras):
            raise ComposeError("paragraph_index вне диапазона")
        return paras[idx]
    if bs.type == "section":
        n = int(bs.value)
        # first paragraph of document if n==0; otherwise after n-th sectPr is not
        # easily available in a single body. Treat as heading fallback.
        raise ComposeError("body_start.type=section не поддержан без отдельной секции в теле")
    raise ComposeError(f"Неизвестный body_start.type: {bs.type}")


def _clear_from(body, start_elem) -> None:
    found = False
    for child in list(body):
        if child.tag == qn("w:sectPr"):
            continue
        if not found:
            if child is start_elem:
                found = True
                body.remove(child)
            continue
        body.remove(child)
    if not found:
        raise ComposeError("Не удалось очистить тело отчёта")


def _resolve_image(work_dir: Path, raw: str) -> Path:
    path = Path(raw)
    if path.is_file():
        return path
    return (work_dir / raw).resolve()


def _assert_figure_ok(work_dir: Path, raw: str) -> None:
    path = _resolve_image(work_dir, raw)
    if not path.is_file():
        raise ComposeError(f"Нет файла изображения: {raw}")
    posix = Path(raw).as_posix().replace("\\", "/")
    under_shots = posix.startswith("screenshots/") or (work_dir / "screenshots") in path.parents or path.parent == (work_dir / "screenshots")
    if under_shots:
        manifest = load_manifest(work_dir / "screenshots")
        name = path.name
        entry = next((item for item in manifest if item.get("file") == name), None)
        if not entry or not entry.get("ok"):
            raise ComposeError(f"Скриншот не подтверждён: {name}")


def _set_cloned_text(p_elem, text: str) -> None:
    """Replace cloned prototype paragraph text while stripping leftover breaks and proof errors."""
    for pe in list(p_elem.findall(qn("w:proofErr"))):
        p_elem.remove(pe)
    for br_tag in ("br", "cr"):
        for br in list(p_elem.findall(".//" + qn(f"w:{br_tag}"))):
            parent = br.getparent()
            if parent is not None:
                parent.remove(br)
    nodes = p_elem.findall(".//" + qn("w:t"))
    if not nodes:
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = text
        if text[:1].isspace() or (text and text[-1:].isspace()):
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        r.append(t)
        p_elem.append(r)
        return
    nodes[0].text = text
    if text[:1].isspace() or (text and text[-1:].isspace()):
        nodes[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    first_r = nodes[0].getparent()
    for node in nodes[1:]:
        node.text = ""
    for r in list(p_elem.findall(qn("w:r"))):
        if r is not first_r:
            p_elem.remove(r)


def _first_elem(*elems):
    for el in elems:
        if el is not None:
            return el
    return None


def _set_space_before(p_elem, before: int) -> None:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    sp = pPr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        pPr.append(sp)
    sp.set(qn("w:before"), str(before))


def _strip_ppr(p_elem, *tags: str) -> None:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        return
    for tag in tags:
        for el in pPr.findall(qn(f"w:{tag}")):
            pPr.remove(el)


def _ensure_page_break_before(p_elem) -> None:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    if pPr.find(qn("w:pageBreakBefore")) is None:
        pPr.append(OxmlElement("w:pageBreakBefore"))


def _ensure_keep_next(p_elem) -> None:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    if pPr.find(qn("w:keepNext")) is None:
        pPr.append(OxmlElement("w:keepNext"))


def _ensure_run_bold(p_elem) -> None:
    for r in p_elem.findall(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r.insert(0, rPr)
        if rPr.find(qn("w:b")) is None:
            rPr.append(OxmlElement("w:b"))
        if rPr.find(qn("w:bCs")) is None:
            rPr.append(OxmlElement("w:bCs"))


def _set_run_fonts(rPr, name: str) -> None:
    fonts = rPr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rPr.append(fonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        fonts.set(qn(f"w:{attr}"), name)


def _set_run_sz(rPr, sz: str) -> None:
    for tag in ("sz", "szCs"):
        el = rPr.find(qn(f"w:{tag}"))
        if el is None:
            el = OxmlElement(f"w:{tag}")
            rPr.append(el)
        el.set(qn("w:val"), sz)


def _style_heading_run(p_elem, sz: str, *, bold: bool = True) -> None:
    if bold:
        _ensure_run_bold(p_elem)
    for r in p_elem.findall(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r.insert(0, rPr)
        if not bold:
            for tag in ("b", "bCs"):
                for el in rPr.findall(qn(f"w:{tag}")):
                    rPr.remove(el)
        _set_run_sz(rPr, sz)
        _set_run_fonts(rPr, "Times New Roman")


def _set_p_indent(p_elem, *, left: str | None = None, first_line: str | None = None, hanging: str | None = None) -> None:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    for attr in ("left", "right", "firstLine", "hanging"):
        if qn(f"w:{attr}") in ind.attrib:
            del ind.attrib[qn(f"w:{attr}")]
    if left is not None:
        ind.set(qn("w:left"), left)
    if first_line is not None:
        ind.set(qn("w:firstLine"), first_line)
    if hanging is not None:
        ind.set(qn("w:hanging"), hanging)


def _apply_coursework_dash_tab(p_elem, tab_pos: str = "1276") -> None:
    """Align coursework dash items by adding a left tab stop at tab_pos and splitting marker+space."""
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    for old_tabs in list(pPr.findall(qn("w:tabs"))):
        pPr.remove(old_tabs)
    tabs = OxmlElement("w:tabs")
    tab_def = OxmlElement("w:tab")
    tab_def.set(qn("w:val"), "left")
    tab_def.set(qn("w:pos"), tab_pos)
    tabs.append(tab_def)
    pPr.append(tabs)
    for t in p_elem.findall(".//" + qn("w:t")):
        txt = t.text or ""
        if txt[:2] in ("– ", "— ", "- "):
            t.text = "–"
            r = t.getparent()
            if r is not None:
                idx = list(r).index(t)
                tab_el = OxmlElement("w:tab")
                rest = OxmlElement("w:t")
                rest.text = txt[2:]
                if rest.text[:1].isspace() or rest.text[-1:].isspace():
                    rest.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                r.insert(idx + 1, tab_el)
                r.insert(idx + 2, rest)
            break


def _set_p_spacing(p_elem, *, before: str | None = None, after: str | None = None) -> None:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    sp = pPr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        pPr.append(sp)
    if before is not None:
        sp.set(qn("w:before"), before)
    if after is not None:
        sp.set(qn("w:after"), after)


def _set_p_style(p_elem, style_id: str) -> None:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    st = pPr.find(qn("w:pStyle"))
    if st is None:
        st = OxmlElement("w:pStyle")
        pPr.insert(0, st)
    st.set(qn("w:val"), style_id)


def _remove_p_style(p_elem) -> None:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        return
    for st in list(pPr.findall(qn("w:pStyle"))):
        pPr.remove(st)


def _parse_appendix_heading(text: str) -> tuple[str, str] | None:
    m = re.match(r"^Приложение\s+([А-ЯA-Z])(?:\s*[—–-]\s*(.+))?$", text.strip())
    if not m:
        return None
    return m.group(1), (m.group(2) or "").strip()


def _center_p(p_elem) -> None:
    _set_p_jc(p_elem, "center")


def _set_p_jc(p_elem, val: str) -> None:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    _strip_ppr(p_elem, "ind")
    jc = pPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        pPr.append(jc)
    jc.set(qn("w:val"), val)


def _is_unnumbered_heading(text: str) -> bool:
    return not re.match(r"^\d+", text.strip())


def _heading_starts_new_page(text: str) -> bool:
    t = " ".join(text.strip().upper().split())
    if t in {"ЗАКЛЮЧЕНИЕ", "ВЫВОД", "ВЫВОДЫ", "ПРИЛОЖЕНИЯ"}:
        return True
    if t.startswith("СПИСОК ИСПОЛЬЗОВАН") or t.startswith("СПИСОК ИСПОЛЬЗУЕМ"):
        return True
    return False


def _is_listing_caption(text: str) -> bool:
    return bool(re.match(r"^Листинг\b", text.strip()))


def _emit_listing_caption(document, proto: Prototypes, text: str):
    elem = _add_cloned(
        document,
        _first_elem(proto.table_caption_p, proto.body_p),
        text,
        proto.body_style,
    )
    _style_listing_caption(elem)
    _ensure_keep_next(elem)
    return elem


def _strip_bookmarks(p_elem) -> None:
    """Sample headings keep TOC bookmarks. Cloning them repeats one name on every heading, and Word's PAGEREF then points at the last copy."""
    for tag in ("bookmarkStart", "bookmarkEnd"):
        for el in list(p_elem.findall(qn(f"w:{tag}"))):
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)


def _add_cloned(
    document,
    proto,
    text: str,
    fallback_style: str | None,
    *,
    keep_page_break: bool = False,
    bold: bool = False,
):
    if proto is None:
        elem = _add_paragraph_style(document, text, fallback_style)
        if bold:
            _ensure_run_bold(elem)
        if keep_page_break:
            _ensure_page_break_before(elem)
        return elem
    new_p = deepcopy(proto)
    _strip_bookmarks(new_p)
    _strip_ppr(new_p, "keepNext", "keepLines", "numPr")
    if not keep_page_break:
        _strip_ppr(new_p, "pageBreakBefore")
    else:
        _ensure_page_break_before(new_p)
    _strip_fields(new_p)
    _set_cloned_text(new_p, text)
    if bold:
        _ensure_run_bold(new_p)
    return _insert_before_sect(document, new_p)


def _add_paragraph_style(document, text: str, style: str | None):
    kwargs = {}
    if style:
        kwargs["style"] = style
    p = document.add_paragraph(text, **kwargs)
    elem = p._element
    parent = elem.getparent()
    if parent is not None:
        parent.remove(elem)
    return _insert_before_sect(document, elem)


def _style_code_paragraph(p_elem) -> None:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    _strip_ppr(p_elem, "keepNext", "keepLines", "numPr", "pageBreakBefore")
    ind = pPr.find(qn("w:ind"))
    if ind is not None:
        pPr.remove(ind)
    jc = pPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        pPr.append(jc)
    jc.set(qn("w:val"), "left")
    sp = pPr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        pPr.append(sp)
    sp.set(qn("w:before"), "0")
    sp.set(qn("w:after"), "0")
    for r in p_elem.findall(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r.insert(0, rPr)
        fonts = rPr.find(qn("w:rFonts"))
        if fonts is None:
            fonts = OxmlElement("w:rFonts")
            rPr.append(fonts)
        fonts.set(qn("w:ascii"), "Courier New")
        fonts.set(qn("w:hAnsi"), "Courier New")
        fonts.set(qn("w:cs"), "Courier New")
        fonts.set(qn("w:eastAsia"), "Courier New")
        for tag in ("b", "bCs", "i", "iCs"):
            for el in rPr.findall(qn(f"w:{tag}")):
                rPr.remove(el)
        sz = rPr.find(qn("w:sz"))
        if sz is None:
            sz = OxmlElement("w:sz")
            rPr.append(sz)
        sz.set(qn("w:val"), "20")
        sz_cs = rPr.find(qn("w:szCs"))
        if sz_cs is None:
            sz_cs = OxmlElement("w:szCs")
            rPr.append(sz_cs)
        sz_cs.set(qn("w:val"), "20")


def _add_code(document, text: str, proto: Prototypes) -> None:
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if not lines:
        lines = [""]
    if proto.table is None:
        proto_p = proto.body_p
        for line in lines:
            if proto_p is None:
                elem = _add_paragraph_style(document, line or " ", proto.body_style)
            else:
                new_p = deepcopy(proto_p)
                _set_cloned_text(new_p, line if line else " ")
                elem = _insert_before_sect(document, new_p)
            _style_code_paragraph(elem)
        return
    tbl = deepcopy(proto.table)
    wanted = [[line if line else " "] for line in lines]
    _reshape_table(tbl, wanted)
    _fit_table_width(tbl, _content_dxa(document), 1, col_weights=[1])
    _set_outer_frame(tbl)
    trs = tbl.findall(qn("w:tr"))
    for tr in trs:
        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            tr.insert(0, trPr)
        for hdr in trPr.findall(qn("w:tblHeader")):
            trPr.remove(hdr)
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        for tc in tr.findall(qn("w:tc")):
            _style_listing_cell(tc, first=(tr is trs[0]), last=(tr is trs[-1]))
    _insert_before_sect(document, tbl)


def _set_cell_text(tc, text: str) -> None:
    for t in tc.findall(".//" + qn("w:t")):
        t.text = ""
    paras = tc.findall(qn("w:p"))
    if not paras:
        p = OxmlElement("w:p")
        tc.append(p)
        paras = [p]
    p = paras[0]
    runs = p.findall(qn("w:r"))
    if not runs:
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = text
        r.append(t)
        p.append(r)
        return
    t_nodes = runs[0].findall(qn("w:t"))
    if not t_nodes:
        t = OxmlElement("w:t")
        t.text = text
        runs[0].append(t)
    else:
        t_nodes[0].text = text
    for extra_p in paras[1:]:
        tc.remove(extra_p)


def _content_dxa(document) -> int:
    section = document.sections[-1]
    return max(1, int((section.page_width - section.left_margin - section.right_margin) / 635))


def _reshape_table(tbl, wanted: list[list[str]]) -> None:
    trs = tbl.findall(qn("w:tr"))
    while len(trs) < len(wanted) and trs:
        tbl.append(deepcopy(trs[-1]))
        trs = tbl.findall(qn("w:tr"))
    for extra in trs[len(wanted):]:
        tbl.remove(extra)
    trs = tbl.findall(qn("w:tr"))
    for r_idx, row in enumerate(wanted):
        tcs = trs[r_idx].findall(qn("w:tc"))
        while len(tcs) < len(row) and tcs:
            trs[r_idx].append(deepcopy(tcs[-1]))
            tcs = trs[r_idx].findall(qn("w:tc"))
        for extra in list(tcs[len(row):]):
            trs[r_idx].remove(extra)
        tcs = trs[r_idx].findall(qn("w:tc"))
        for c_idx, value in enumerate(row):
            if c_idx < len(tcs):
                _set_cell_text(tcs[c_idx], value)


def _tbl_borders(tbl):
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    return borders


def _set_border(borders, name: str, val: str, sz: str = "4") -> None:
    el = borders.find(qn(f"w:{name}"))
    if el is None:
        el = OxmlElement(f"w:{name}")
        borders.append(el)
    el.set(qn("w:val"), val)
    if val in {"nil", "none"}:
        return
    el.set(qn("w:sz"), sz)
    el.set(qn("w:space"), "0")
    el.set(qn("w:color"), "000000")


def _set_outer_frame(tbl) -> None:
    borders = _tbl_borders(tbl)
    for name in ("top", "left", "bottom", "right"):
        _set_border(borders, name, "single")
    _set_border(borders, "insideH", "nil")
    _set_border(borders, "insideV", "nil")


def _last_row_bottom(tbl, val: str) -> None:
    borders = _tbl_borders(tbl)
    _set_border(borders, "bottom", val)
    trs = tbl.findall(qn("w:tr"))
    if not trs:
        return
    for tc in trs[-1].findall(qn("w:tc")):
        tcPr = tc.find(qn("w:tcPr"))
        if tcPr is None:
            tcPr = OxmlElement("w:tcPr")
            tc.insert(0, tcPr)
        tc_borders = tcPr.find(qn("w:tcBorders"))
        if tc_borders is None:
            tc_borders = OxmlElement("w:tcBorders")
            tcPr.append(tc_borders)
        _set_border(tc_borders, "bottom", val)


def _nil_bottom_border(tbl) -> None:
    _last_row_bottom(tbl, "nil")


def _restore_bottom_border(tbl) -> None:
    """Кусок таблицы на странице закрывается нижней линией, а не обрывается."""
    _last_row_bottom(tbl, "single")


def _style_listing_cell(tc, *, first: bool, last: bool) -> None:
    _set_cell_white(tc)
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)
    tc_borders = tcPr.find(qn("w:tcBorders"))
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tcPr.append(tc_borders)
    _set_border(tc_borders, "left", "single")
    _set_border(tc_borders, "right", "single")
    _set_border(tc_borders, "top", "single" if first else "nil")
    _set_border(tc_borders, "bottom", "single" if last else "nil")
    for p in tc.findall(qn("w:p")):
        _style_code_paragraph(p)


def _style_listing_caption(p_elem) -> None:
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    _strip_ppr(p_elem, "ind", "pageBreakBefore")
    jc = pPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        pPr.append(jc)
    jc.set(qn("w:val"), "left")
    for r in p_elem.findall(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r.insert(0, rPr)
        for tag in ("b", "bCs"):
            for el in rPr.findall(qn(f"w:{tag}")):
                rPr.remove(el)
        if rPr.find(qn("w:i")) is None:
            rPr.append(OxmlElement("w:i"))
        if rPr.find(qn("w:iCs")) is None:
            rPr.append(OxmlElement("w:iCs"))
        _set_run_sz(rPr, "24")
        _set_run_fonts(rPr, "Times New Roman")


def _set_cell_white(tc) -> None:
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcPr.append(shd)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "FFFFFF")


def _normalize_col_widths(widths: list[int], total: int, min_dxa: int | list[int]) -> list[int]:
    """Clamp column widths to per-column minimums and normalize their sum to total."""
    n = len(widths)
    if n == 0 or total <= 0:
        return widths
    if isinstance(min_dxa, int):
        mins = [max(200, min(min_dxa, total // max(n * 2, 1)))] * n
    else:
        mins = [max(200, int(m)) for m in min_dxa]
        if sum(mins) > total and sum(mins) > 0:
            scale = total / sum(mins)
            mins = [max(200, int(m * scale)) for m in mins]
    widths = [max(mins[i], int(widths[i])) for i in range(n)]
    if sum(widths) != total:
        extra = total - sum(mins)
        slack = [max(0, widths[i] - mins[i]) for i in range(n)]
        slack_sum = sum(slack)
        if extra >= 0 and slack_sum > 0:
            widths = [mins[i] + int(extra * slack[i] / slack_sum) for i in range(n)]
        elif extra >= 0:
            widths = [mins[i] + extra // n for i in range(n)]
        else:
            s = sum(widths)
            widths = [max(200, int(w * total / s)) for w in widths]
    diff = total - sum(widths)
    if diff != 0:
        idx = max(range(n), key=lambda i: widths[i] - mins[i])
        widths[idx] = max(200, widths[idx] + diff)
    return [max(1, int(w)) for w in widths]


# «№» и поля ячейки: одна цифра, без запаса на соседние столбцы.
INDEX_COL_DXA = 480


def _is_index_header(text: str) -> bool:
    t = " ".join((text or "").replace("\xa0", " ").split()).casefold()
    return t in {"№", "№ п/п", "№ п.п.", "#"}


def _pin_index_columns(widths: list[int], headers: list[str], total: int) -> list[int]:
    """Колонка номера вмещает одну цифру, освобождённая ширина уходит остальным столбцам."""
    index = [i for i, h in enumerate(headers) if i < len(widths) and _is_index_header(h)]
    if not index or total <= 0:
        return widths
    others = [i for i in range(len(widths)) if i not in index]
    if not others:
        return widths
    leftover = total - INDEX_COL_DXA * len(index)
    if leftover <= 0:
        return widths
    base = sum(max(widths[i], 1) for i in others)
    acc = 0
    pinned = list(widths)
    for i in index:
        pinned[i] = INDEX_COL_DXA
    for n, i in enumerate(others):
        if n == len(others) - 1:
            pinned[i] = max(1, leftover - acc)
        else:
            share = max(1, int(leftover * max(widths[i], 1) / base))
            pinned[i] = share
            acc += share
    return pinned


def _content_col_min_widths(
    headers: list[str], rows: list[list[str]], ncols: int, width_dxa: int
) -> list[int]:
    """Estimate minimum column widths in dxa so single unbreakable tokens do not wrap mid-word."""
    base_floor = max(950, width_dxa // max(ncols * 8, 1))
    cap_floor = max(base_floor, int(width_dxa * 0.35))
    mins: list[int] = []
    for i in range(ncols):
        max_tok = 0
        cells = ([headers[i]] if i < len(headers) else []) + [
            row[i] for row in rows if i < len(row)
        ]
        for raw in cells:
            cell = raw.strip()
            if cell.startswith("http"):
                max_tok = max(max_tok, min(len(cell), 14))
                continue
            for tok in re.split(r"[\s/\-]+", cell):
                if tok:
                    max_tok = max(max_tok, len(tok))
        est = max_tok * 130 + 280
        mins.append(max(base_floor, min(cap_floor, est)))
    return mins


def _content_col_weights(headers: list[str], rows: list[list[str]], ncols: int) -> list[int]:
    weights: list[int] = []
    for i in range(ncols):
        header_len = len(headers[i]) if i < len(headers) else 1
        longest = header_len * 2
        for row in rows:
            if i < len(row):
                cell = row[i].strip()
                n = min(len(cell), 24) if cell.startswith("http") else len(cell)
                longest = max(longest, n)
        weights.append(max(longest, 2))
    return weights


def _fit_table_width(
    tbl,
    width_dxa: int,
    ncols: int,
    col_weights: list[int] | None = None,
    headers: list[str] | None = None,
    rows: list[list[str]] | None = None,
    min_widths: list[int] | None = None,
) -> None:
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(width_dxa))
    tblW.set(qn("w:type"), "dxa")
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")
    grid = tbl.find(qn("w:tblGrid"))
    old = []
    if grid is not None:
        old = [int(col.get(qn("w:w") or "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w") or 0) for col in grid.findall(qn("w:gridCol"))]
    min_dxa: int | list[int]
    if col_weights is not None and len(col_weights) == ncols and sum(max(w, 1) for w in col_weights) > 0:
        total_w = sum(max(w, 1) for w in col_weights)
        floor = max(950, width_dxa // max(ncols * 8, 1))
        if min_widths is None and headers is not None:
            min_widths = _content_col_min_widths(headers, rows or [], ncols, width_dxa)
        min_dxa = min_widths if (min_widths is not None and len(min_widths) == ncols) else floor
        widths = [max(min_dxa[i] if isinstance(min_dxa, list) else min_dxa, int(width_dxa * max(col_weights[i], 1) / total_w)) for i in range(ncols)]
        cap = max(floor, int(width_dxa * (0.42 if ncols >= 5 else 0.45)))
        widths = [min(max(min_dxa[i] if isinstance(min_dxa, list) else min_dxa, cap), w) for i, w in enumerate(widths)]
    elif len(old) == ncols and sum(old) > 0:
        total_w = sum(old)
        widths = [max(200, int(w * width_dxa / total_w)) for w in old]
        min_dxa = 200
    else:
        base = width_dxa // max(ncols, 1)
        widths = [base] * ncols
        min_dxa = max(200, base)
    widths = _normalize_col_widths(widths, width_dxa, min_dxa)
    if headers:
        widths = _pin_index_columns(widths, headers, width_dxa)
    if grid is None:
        grid = OxmlElement("w:tblGrid")
        tbl.insert(1, grid)
    for col in list(grid.findall(qn("w:gridCol"))):
        grid.remove(col)
    for w in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(w))
        grid.append(col)
    for tr in tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        for extra in tcs[len(widths):]:
            tr.remove(extra)
        tcs = tr.findall(qn("w:tc"))
        for i, tc in enumerate(tcs):
            if i >= len(widths):
                break
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = OxmlElement("w:tcPr")
                tc.insert(0, tcPr)
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.insert(0, tcW)
            tcW.set(qn("w:w"), str(widths[i]))
            tcW.set(qn("w:type"), "dxa")
            _set_cell_white(tc)


AFTER_TABLE_TWIPS = "340"


def _strip_fields(p_elem) -> None:
    for el in list(p_elem.findall(".//" + qn("w:fldChar"))):
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
    for el in list(p_elem.findall(".//" + qn("w:instrText"))):
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
    for el in list(p_elem.findall(".//" + qn("w:fldSimple"))):
        parent = el.getparent()
        if parent is None:
            continue
        idx = list(parent).index(el)
        for child in list(el):
            parent.insert(idx, child)
            idx += 1
        parent.remove(el)


def _insert_table_caption(document, proto: Prototypes, text: str) -> None:
    if proto.table_caption_p is None:
        return
    cap = deepcopy(proto.table_caption_p)
    _strip_fields(cap)
    _set_cloned_text(cap, text)
    _ensure_keep_next(cap)
    _insert_before_sect(document, cap)


def _finish_data_table(tbl, headers: list[str], rows: list[list[str]], width_dxa: int, hide_bottom: bool) -> None:
    wanted = [headers] + rows if headers else rows
    _reshape_table(tbl, wanted)
    tr0 = tbl.findall(qn("w:tr"))
    ncols = len(tr0[0].findall(qn("w:tc"))) if tr0 else max(
        (len(headers) if headers else 0), max((len(r) for r in rows), default=0), 1
    )
    _fit_table_width(
        tbl,
        width_dxa,
        ncols,
        col_weights=_content_col_weights(headers, rows, ncols),
        headers=headers,
        rows=rows,
        min_widths=_content_col_min_widths(headers, rows, ncols, width_dxa),
    )
    trs = tbl.findall(qn("w:tr"))
    for i, tr in enumerate(trs):
        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            tr.insert(0, trPr)
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        if i == 0 and headers and trPr.find(qn("w:tblHeader")) is None:
            trPr.append(OxmlElement("w:tblHeader"))
    if hide_bottom:
        _nil_bottom_border(tbl)


def _uniform_grid(headers: list[str], rows: list[list[str]]) -> tuple[list[str], list[list[str]]]:
    ncols = len(headers) if headers else max((len(r) for r in rows), default=0)
    ncols = max(ncols, 1)
    extra = next((i + 1 for i, r in enumerate(rows) if len(r) > ncols), None)
    if extra is not None:
        raise ComposeError(
            f"В таблице строка {extra} с лишней ячейкой (нужно {ncols} столбцов). "
            "Символ «|» внутри ячейки пишите как \\|"
        )
    hdr = (list(headers) + [""] * ncols)[:ncols]
    data = [(list(r) + [""] * ncols)[:ncols] for r in rows]
    return hdr, data


def _add_table(document, proto: Prototypes, caption: str, n: int | str, headers: list[str], rows: list[list[str]], template: str) -> None:
    if proto.table is None:
        raise ComposeError("В эталоне нет образца таблицы")
    headers, data = _uniform_grid(headers, rows)
    _insert_table_caption(document, proto, template.format(n=n, caption=caption))
    tbl = deepcopy(proto.table)
    _finish_data_table(tbl, headers, data, _content_dxa(document), hide_bottom=False)
    _insert_before_sect(document, tbl)


def replace_body(
    docx_path: Path,
    report_md: Path,
    title_fields: TitleFields,
    work_dir: Path,
) -> None:
    docx_path = Path(docx_path)
    work_dir = Path(work_dir)
    assert_not_sample(docx_path)
    if not title_fields.confirmed:
        raise ComposeError("title-fields.yaml не подтверждён")
    blocks = parse_report_md(Path(report_md).read_text(encoding="utf-8"))
    for block in blocks:
        if block.kind == "figure":
            _assert_figure_ok(work_dir, block.path)
    document = Document(str(docx_path))
    start = _find_body_start(document.element.body, title_fields)
    proto = collect_prototypes(document, start)
    needs_fig = any(b.kind == "figure" for b in blocks)
    if needs_fig and (proto.figure_p is None or proto.figure_caption_p is None):
        raise ComposeError("В эталоне нет образца рисунка")
    needs_tbl = any(b.kind == "table" for b in blocks)
    if needs_tbl and proto.table is None:
        raise ComposeError("В эталоне нет образца таблицы")
    _clear_from(document.element.body, start)
    toc_h = _add_cloned(
        document,
        _first_elem(proto.h1_center_p, proto.h1_p),
        "СОДЕРЖАНИЕ",
        proto.heading_styles.get(1) or proto.body_style,
        keep_page_break=True,
        bold=True,
    )
    _style_heading_run(toc_h, "36")
    _center_p(toc_h)
    fig_n = 0
    tbl_n = 0
    lst_n = 0
    current_sec = ""
    in_bibliography = False
    is_coursework = title_fields.document_mode == "coursework"
    use_section_nums = title_fields.numbering == "section"
    after_table = False
    first_content_h1 = True
    first_numbered_h1 = True

    def _fmt_num(n: int) -> int | str:
        if use_section_nums and current_sec:
            return f"{current_sec}.{n}"
        return n

    def _set_section(sec: str) -> None:
        nonlocal current_sec, fig_n, tbl_n, lst_n
        if sec != current_sec:
            current_sec = sec
            if use_section_nums:
                fig_n = 0
                tbl_n = 0
                lst_n = 0

    def _emit_gap(elem) -> None:
        nonlocal after_table
        if not after_table or elem is None:
            return
        after_table = False
        pPr = elem.find(qn("w:pPr"))
        if pPr is not None and pPr.find(qn("w:pageBreakBefore")) is not None:
            return
        sp = pPr.find(qn("w:spacing")) if pPr is not None else None
        cur = (
            int(sp.get(qn("w:before")) or 0)
            if (sp is not None and sp.get(qn("w:before")) is not None)
            else 0
        )
        if cur < int(AFTER_TABLE_TWIPS):
            _set_space_before(elem, int(AFTER_TABLE_TWIPS))

    last_visual = None
    in_appendix = False

    def _note_text() -> None:
        nonlocal last_visual
        last_visual = None

    def _note_object() -> None:
        nonlocal last_visual
        if last_visual == "object" and not in_appendix:
            raise ComposeError(
                "Между рисунком и рисунком, рисунком и таблицей или таблицей и таблицей нужен текст"
            )
        last_visual = "object"

    for block in blocks:
        if block.kind == "heading" and block.text.strip().upper() in {"СОДЕРЖАНИЕ", "CONTENTS"}:
            continue
        if block.kind == "heading":
            _note_text()
            app = _parse_appendix_heading(block.text) if (is_coursework and block.level == 1) else None
            if app is not None:
                in_bibliography = False
                in_appendix = True
                letter, app_title = app
                _set_section(letter)
                elem = _add_cloned(
                    document,
                    proto.body_p,
                    f"Приложение {letter}",
                    proto.body_style,
                    keep_page_break=True,
                    bold=True,
                )
                _remove_p_style(elem)
                _center_p(elem)
                _set_p_spacing(elem, before="0", after="0")
                _ensure_keep_next(elem)
                _style_heading_run(elem, "28", bold=True)
                if app_title:
                    title_elem = _add_cloned(
                        document,
                        proto.body_p,
                        app_title,
                        proto.body_style,
                        keep_page_break=False,
                        bold=False,
                    )
                    _remove_p_style(title_elem)
                    _center_p(title_elem)
                    _set_p_spacing(title_elem, before="0", after="240")
                    _style_heading_run(title_elem, "28", bold=False)
                _emit_gap(elem)
            elif is_coursework and in_bibliography and block.level >= 2:
                elem = _add_cloned(
                    document,
                    proto.body_p,
                    block.text.strip().upper(),
                    proto.body_style,
                    keep_page_break=False,
                    bold=False,
                )
                _remove_p_style(elem)
                _center_p(elem)
                _set_p_spacing(elem, before="340", after="340")
                _ensure_keep_next(elem)
                _style_heading_run(elem, "28", bold=False)
                _emit_gap(elem)
            elif is_coursework and block.level >= 3:
                elem = _add_cloned(
                    document,
                    proto.body_p,
                    block.text,
                    proto.body_style,
                    keep_page_break=False,
                    bold=True,
                )
                _remove_p_style(elem)
                _set_p_jc(elem, "left")
                _set_p_indent(elem, left="709")
                _set_p_spacing(elem, before="850", after="567")
                _ensure_keep_next(elem)
                _style_heading_run(elem, "28", bold=True)
                _emit_gap(elem)
            elif block.level >= 2:
                elem = _add_cloned(
                    document,
                    _first_elem(proto.h2_p, proto.h1_p),
                    block.text,
                    proto.heading_styles.get(block.level) or proto.body_style,
                    keep_page_break=_heading_starts_new_page(block.text),
                    bold=True,
                )
                _style_heading_run(elem, "32")
                if is_coursework:
                    _set_p_indent(elem, left="709")
                    _set_p_spacing(elem, before="850", after="567")
                    _ensure_keep_next(elem)
                _emit_gap(elem)
            else:
                in_appendix = False
                norm_h1 = " ".join(block.text.strip().upper().split())
                in_bibliography = (
                    norm_h1.startswith("СПИСОК ИСПОЛЬЗОВАН")
                    or norm_h1.startswith("СПИСОК ИСПОЛЬЗУЕМ")
                )
                m_sec = re.match(r"^(\d+)\b", block.text.strip())
                if m_sec:
                    _set_section(m_sec.group(1))
                elif in_bibliography or norm_h1 in {"ВВЕДЕНИЕ", "ЗАКЛЮЧЕНИЕ", "ВЫВОД", "ВЫВОДЫ", "ПРИЛОЖЕНИЯ"}:
                    _set_section("")
                unnumbered = _is_unnumbered_heading(block.text)
                h_proto = (
                    _first_elem(proto.h1_center_p, proto.h1_p)
                    if unnumbered
                    else proto.h1_p
                )
                keep_break = (
                    first_content_h1
                    or (not unnumbered)
                    or _heading_starts_new_page(block.text)
                )
                elem = _add_cloned(
                    document,
                    h_proto,
                    block.text,
                    proto.heading_styles.get(1) or proto.body_style,
                    keep_page_break=keep_break,
                    bold=True,
                )
                _style_heading_run(elem, "36")
                if unnumbered:
                    _center_p(elem)
                elif is_coursework:
                    _set_p_indent(elem, left="709")
                    _set_p_spacing(elem, before="0", after="567")
                    _ensure_keep_next(elem)
                first_content_h1 = False
                if not unnumbered:
                    first_numbered_h1 = False
                _emit_gap(elem)
        elif block.kind == "dash":
            _note_text()
            elem = _add_cloned(
                document,
                proto.dash_p if proto.dash_p is not None else proto.body_p,
                block.text,
                proto.body_style,
            )
            if is_coursework:
                _set_p_indent(elem, left="1276", hanging="567")
                _apply_coursework_dash_tab(elem, "1276")
            _emit_gap(elem)
        elif block.kind == "paragraph":
            _note_text()
            if _is_toc_line(block.text):
                continue
            if _is_listing_caption(block.text):
                _emit_listing_caption(document, proto, block.text)
                elem = None
            else:
                elem = _add_cloned(document, proto.body_p, block.text, proto.body_style)
            _emit_gap(elem)
        elif block.kind == "figure":
            _note_object()
            fig_n += 1
            append_cloned_figure(
                document,
                proto.figure_p,
                proto.figure_caption_p,
                _resolve_image(work_dir, block.path),
                block.caption,
                _fmt_num(fig_n),
                title_fields.figure_caption,
                proto.max_width_emu,
                max_height_emu=4_200_000 if is_coursework else MAX_FIGURE_HEIGHT_EMU,
            )
        elif block.kind == "table":
            _note_object()
            tbl_n += 1
            _add_table(
                document,
                proto,
                block.caption,
                _fmt_num(tbl_n),
                block.headers,
                block.rows,
                title_fields.table_caption,
            )
            after_table = True
        elif block.kind == "code":
            _note_text()
            if block.caption:
                if _is_listing_caption(block.caption):
                    cap_text = block.caption
                else:
                    lst_n += 1
                    cap_text = title_fields.listing_caption.format(
                        n=_fmt_num(lst_n), caption=block.caption
                    )
                cap_elem = _emit_listing_caption(document, proto, cap_text)
                _emit_gap(cap_elem)
            _add_code(document, block.text, proto)
            after_table = True
    insert_word_toc(document, tab_pos_dxa=_content_dxa(document))
    document.save(str(docx_path))


def main() -> int:
    p = argparse.ArgumentParser()
    p.add_argument("--docx", required=True)
    p.add_argument("--md", required=True)
    p.add_argument("--title-fields", required=True)
    p.add_argument("--work-dir", required=True)
    args = p.parse_args()
    try:
        replace_body(
            Path(args.docx),
            Path(args.md),
            load_title_fields(Path(args.title_fields)),
            Path(args.work_dir),
        )
    except ComposeError as exc:
        print(str(exc), file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
