# -*- coding: utf-8 -*-
"""通用中文/中英混排 DOCX 一键排版与 OOXML 规范修复脚本（v2）。

功能：
1. 对符合条件的长正文与表格说明单元格写入原生 OOXML 中文排版属性：
   - JUSTIFY 两端对齐 + kinsoku="1" + overflowPunct="1" + autoSpaceDE="1" + autoSpaceDN="1"
   - 支持 --no-wordwrap0（面向学位论文：仅靠清理中英边界手工空格 + 原生微距，不机械撕裂 SSH/IP/表5-1 等短缩写）
     或默认写入 w:wordWrap="0"（面向密集长代码标识符的课程实验报告）
   - 严格按 ECMA-376 CT_PPr 顺序插入，不写入任何零宽/不可见字符
2. 清理同一 run 内中英文/中数字边界多余手工普通空格（保留编号 '1. ' 与图注 '图1-1 '）
3. 可选修复参考文献段落（--fix-refs）：统一 [N]\t正文 悬挂制表符（默认 21pt）、中英文统一两端对齐、
   关闭 snapToGrid 并设精确行距/段后距，根治中英混排右端参差与序号回行错位
4. 可选修复表后被文档网格撑大的空白隔离段（--fix-table-spacers）：设为 snapToGrid="0" + 精确 6pt 高度
5. 可选修复旧 .doc 模板 compressPunctuation 导致的 URL 整条踢行（--fix-url-wrap -> doNotCompress）
6. 修复 word/document.xml 与 word/styles.xml 子元素顺序、补齐 <w:shd w:val="clear"/>、
   移除 word/settings.xml 废弃的 <w:uiCompat97To2003/>，并清除 ZIP 空目录条目（*/），内置 Windows 瞬时文件锁重试。

用法示例：
  python fix_docx_cjk.py --input report.docx --output report_fixed.docx
  python fix_docx_cjk.py --input thesis.docx --output thesis_fixed.docx --no-wordwrap0 --fix-url-wrap --fix-refs --fix-table-spacers
"""
import argparse
import os
import re
import time
import zipfile
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

_PPR_ORDER = {
    name: idx
    for idx, name in enumerate([
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
        "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
        "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
        "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
        "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
        "suppressOverlap", "jc", "textDirection", "textAlignment",
        "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
        "sectPr", "pPrChange",
    ])
}

_TBLPR_ORDER = {
    name: idx
    for idx, name in enumerate([
        "tblStyle", "tblpPr", "tblOverlap", "bidiVisual",
        "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc",
        "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout",
        "tblCellMar", "tblLook", "tblCaption", "tblDescription",
    ])
}

_TCPR_ORDER = {
    name: idx
    for idx, name in enumerate([
        "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders",
        "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign",
        "hideMark", "headers",
    ])
}

_STYLE_ORDER = {
    name: idx
    for idx, name in enumerate([
        "name", "aliases", "basedOn", "next", "link", "autoRedefine",
        "hidden", "uiPriority", "semiHidden", "unhideWhenUsed", "qFormat",
        "locked", "personal", "personalCompose", "personalReply", "rsid",
        "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr",
    ])
}

_TCMAR_ORDER = {name: idx for idx, name in enumerate(["top", "left", "start", "bottom", "right", "end"])}
_BORDER_ORDER = {
    name: idx
    for idx, name in enumerate(["top", "left", "start", "bottom", "right", "end", "insideH", "insideV", "tl2br", "tr2bl"])
}


def insert_ordered(parent, el, order_map):
    local_name = el.tag.split("}")[-1]
    tag = qn(f"w:{local_name}")
    for existing in list(parent.findall(tag)):
        parent.remove(existing)
    rank = order_map.get(local_name, 999)
    for i, child in enumerate(list(parent)):
        if order_map.get(child.tag.split("}")[-1], 999) > rank:
            parent.insert(i, el)
            return
    parent.append(el)


def set_ppr_onoff(pPr, local_name, val):
    el = OxmlElement(f"w:{local_name}")
    el.set(qn("w:val"), val)
    insert_ordered(pPr, el, _PPR_ORDER)


def clean_prose_text(text):
    """清理中英文/中数字边界的手工普通空格，保留图/表编号空格及英文词组内部空格。"""
    if not text or not text.strip():
        return text
    if re.search(r" {4,}", text):
        return text
    prefix = ""
    rest = text
    m = re.match(r"^((?:图|表)\d+-\d+ |\d+\. |\[\d+\]\s+)", text)
    if m:
        prefix = m.group(1)
        rest = text[len(prefix):]

    s = re.sub(r"[ \t]{2,}", " ", rest)
    s = re.sub(r"([\u4e00-\u9fff])[ ]+([A-Za-z0-9_\.\'\[\+\-≥≤×/])", r"\1\2", s)
    s = re.sub(r"([A-Za-z0-9_\)\]\'\"%])[ ]+([\u4e00-\u9fff])", r"\1\2", s)
    s = re.sub(r"([①②③④⑤⑥⑦⑧⑨⑩])[ ]+", r"\1", s)
    s = re.sub(r"[ ]+([，。；：！？、）])", r"\1", s)
    s = re.sub(r"([（])[ ]+", r"\1", s)
    s = re.sub(r"[ ]*→[ ]*", "→", s)
    s = re.sub(r"(图|表)[ ]+(\d+-\d+)", r"\1\2", s)
    return prefix + s


def is_reference_paragraph(p):
    return bool(re.match(r"^\[\d+\][\s\t]+\S", p.text.strip()))


def is_prose_paragraph(p, min_chars=24):
    """判断段落是否属于需要施加中文混排两端对齐的正文/说明段落（跳过封面、标题、居中图注、参考文献、空行）。"""
    txt = p.text.strip()
    if len(txt) < min_chars:
        return False
    if p.alignment in (WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT):
        return False
    if is_reference_paragraph(p):
        return False
    if re.match(r"^(第[一二三四五六七八九十\d]+[章节]|[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）|图\d+-\d+|表\d+-\d+)", txt):
        return False
    if p._element.xpath(".//*[local-name()='drawing' or local-name()='pict']"):
        return False
    if not re.search(r"[\u4e00-\u9fff]", txt):
        return False
    return True


def iter_all_paragraphs(container, seen_tcs):
    for p in container.paragraphs:
        yield p
    for tbl in container.tables:
        for row in tbl.rows:
            for cell in row.cells:
                if cell._tc in seen_tcs:
                    continue
                seen_tcs.add(cell._tc)
                yield from iter_all_paragraphs(cell, seen_tcs)


def fix_reference_paragraph(p, indent_pt=21.0, line_pt=17.2, space_after_pt=6.8):
    """统一参考文献段落为悬挂制表符对齐 + 两端对齐 + 关闭文档网格对齐。"""
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(line_pt)
    p.paragraph_format.left_indent = Pt(indent_pt)
    p.paragraph_format.first_line_indent = Pt(-indent_pt)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after_pt)
    p.paragraph_format.keep_together = True

    pPr = p._p.get_or_add_pPr()
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "left")
    tab.set(qn("w:pos"), str(int(round(indent_pt * 20))))
    tabs.append(tab)
    insert_ordered(pPr, tabs, _PPR_ORDER)
    set_ppr_onoff(pPr, "snapToGrid", "0")
    set_ppr_onoff(pPr, "kinsoku", "1")
    set_ppr_onoff(pPr, "overflowPunct", "1")
    set_ppr_onoff(pPr, "autoSpaceDE", "1")
    set_ppr_onoff(pPr, "autoSpaceDN", "1")

    # Replace leading "[N] " (space) with "[N]\t" (tab) in the first non-empty run(s)
    if p.runs:
        first_txt = p.runs[0].text or ""
        m = re.match(r"^(\[\d+\])[ ]+(.*)$", first_txt)
        if m:
            p.runs[0].text = m.group(1) + "\t" + m.group(2)
        elif re.fullmatch(r"\[\d+\]", first_txt) and len(p.runs) > 1:
            second_txt = p.runs[1].text or ""
            if second_txt.startswith(" "):
                p.runs[1].text = "\t" + second_txt.lstrip(" ")


def is_monospace_run(r):
    """Avoid touching whitespace inside inline monospace code runs (Consolas/Courier/etc.)."""
    rPr = r._r.find(qn("w:rPr"))
    if rPr is None:
        return False
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        return False
    font_name = (rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi")) or "").lower()
    return any(m in font_name for m in ("consolas", "courier", "mono", "menlo", "fira code", "source code"))


def fix_table_spacers_in_doc(doc, spacer_pt=6.0, skip_set=None):
    """将紧跟在表格后的空段设为 snapToGrid=0 + 精确 6pt 高度，避免被 docGrid 撑大成 ~20pt 空白。"""
    body = doc.element.body
    children = list(body)
    fixed = 0
    skip_set = skip_set or set()
    for idx in range(len(children) - 1):
        if children[idx].tag == qn("w:tbl") and children[idx + 1].tag == qn("w:p"):
            p_el = children[idx + 1]
            if p_el in skip_set:
                continue
            txt = "".join(t.text or "" for t in p_el.iter(qn("w:t"))).strip()
            has_draw = bool(p_el.xpath(".//*[local-name()='drawing' or local-name()='pict']"))
            pPr = p_el.find(qn("w:pPr"))
            has_sect_or_br = (
                (pPr is not None and pPr.find(qn("w:sectPr")) is not None)
                or bool(p_el.xpath(".//*[local-name()='br']"))
            )
            if not txt and not has_draw and not has_sect_or_br:
                # Skip already-compact spacers so count reflects actual repairs
                if pPr is not None:
                    snap = pPr.find(qn("w:snapToGrid"))
                    sp_old = pPr.find(qn("w:spacing"))
                    if (
                        snap is not None and snap.get(qn("w:val")) == "0"
                        and sp_old is not None and sp_old.get(qn("w:lineRule")) == "exact"
                        and int(sp_old.get(qn("w:line")) or "999") <= 200
                    ):
                        continue
                else:
                    pPr = OxmlElement("w:pPr")
                    p_el.insert(0, pPr)
                set_ppr_onoff(pPr, "snapToGrid", "0")
                sp_el = OxmlElement("w:spacing")
                sp_el.set(qn("w:before"), "0")
                sp_el.set(qn("w:after"), "0")
                sp_el.set(qn("w:line"), str(int(round(spacer_pt * 20))))
                sp_el.set(qn("w:lineRule"), "exact")
                insert_ordered(pPr, sp_el, _PPR_ORDER)
                ind_el = OxmlElement("w:ind")
                ind_el.set(qn("w:firstLine"), "0")
                insert_ordered(pPr, ind_el, _PPR_ORDER)
                rPr = OxmlElement("w:rPr")
                sz = OxmlElement("w:sz")
                sz.set(qn("w:val"), "8")
                szCs = OxmlElement("w:szCs")
                szCs.set(qn("w:val"), "8")
                rPr.append(sz)
                rPr.append(szCs)
                insert_ordered(pPr, rPr, _PPR_ORDER)
                fixed += 1
    return fixed


def _sort_children_by_order(root, parent_tag, order_map):
    changed = 0
    for parent in root.iter(f"{{{W_NS}}}{parent_tag}"):
        children = list(parent)
        children_sorted = sorted(
            children,
            key=lambda c: order_map.get(c.tag.split("}")[-1], 999),
        )
        if children != children_sorted:
            changed += 1
            for c in children:
                parent.remove(c)
            for c in children_sorted:
                parent.append(c)
    return changed


def repair_document_xml(raw_bytes):
    root = etree.fromstring(raw_bytes)
    n = 0
    n += _sort_children_by_order(root, "pPr", _PPR_ORDER)
    n += _sort_children_by_order(root, "tblPr", _TBLPR_ORDER)
    n += _sort_children_by_order(root, "tcPr", _TCPR_ORDER)
    n += _sort_children_by_order(root, "tcMar", _TCMAR_ORDER)
    n += _sort_children_by_order(root, "tblCellMar", _TCMAR_ORDER)
    n += _sort_children_by_order(root, "tblBorders", _BORDER_ORDER)
    n += _sort_children_by_order(root, "tcBorders", _BORDER_ORDER)
    for shd in root.iter(f"{{{W_NS}}}shd"):
        if f"{{{W_NS}}}val" not in shd.attrib:
            shd.set(f"{{{W_NS}}}val", "clear")
            n += 1
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), n


def repair_styles_xml(raw_bytes):
    root = etree.fromstring(raw_bytes)
    changed = _sort_children_by_order(root, "style", _STYLE_ORDER)
    changed += _sort_children_by_order(root, "pPr", _PPR_ORDER)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), changed


def repair_settings_xml(raw_bytes, fix_url_wrap=False):
    root = etree.fromstring(raw_bytes)
    changed = 0
    for el in list(root.findall(f"{{{W_NS}}}uiCompat97To2003")):
        root.remove(el)
        changed += 1
    if fix_url_wrap:
        csc = root.find(f"{{{W_NS}}}characterSpacingControl")
        if csc is not None and csc.get(f"{{{W_NS}}}val") != "doNotCompress":
            csc.set(f"{{{W_NS}}}val", "doNotCompress")
            changed += 1
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), changed


def finalize_docx_zip(docx_path, fix_url_wrap=False):
    tmp_path = docx_path + ".cjkfix.tmp"
    dir_removed = 0
    doc_fixed = 0
    styles_fixed = 0
    settings_fixed = 0
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(
        tmp_path, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            if item.filename.endswith("/"):
                dir_removed += 1
                continue
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                data, doc_fixed = repair_document_xml(data)
            elif item.filename == "word/styles.xml":
                data, styles_fixed = repair_styles_xml(data)
            elif item.filename == "word/settings.xml":
                data, settings_fixed = repair_settings_xml(data, fix_url_wrap=fix_url_wrap)
            zout.writestr(item, data)
    for attempt in range(8):
        try:
            os.replace(tmp_path, docx_path)
            break
        except PermissionError:
            if attempt == 7:
                raise
            time.sleep(0.4)
    return dir_removed, doc_fixed, styles_fixed, settings_fixed


def process_docx(
    in_path,
    out_path,
    min_chars=24,
    clean_spaces=True,
    skip_top_paras=0,
    use_wordwrap0=True,
    fix_url_wrap=False,
    fix_refs=False,
    ref_indent_pt=21.0,
    ref_line_pt=17.2,
    ref_space_after_pt=6.8,
    fix_table_spacers=False,
):
    doc = docx.Document(in_path)
    seen_tcs = set()
    patched_prose = 0
    patched_refs = 0
    cleaned_runs = 0

    top_set = set(p._p for p in doc.paragraphs[:skip_top_paras])
    for p in iter_all_paragraphs(doc, seen_tcs):
        if p._p in top_set:
            continue
        if fix_refs and is_reference_paragraph(p):
            fix_reference_paragraph(
                p,
                indent_pt=ref_indent_pt,
                line_pt=ref_line_pt,
                space_after_pt=ref_space_after_pt,
            )
            patched_refs += 1
            continue
        pPr = p._p.get_or_add_pPr()
        if is_prose_paragraph(p, min_chars=min_chars):
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            set_ppr_onoff(pPr, "kinsoku", "1")
            if use_wordwrap0:
                set_ppr_onoff(pPr, "wordWrap", "0")
            set_ppr_onoff(pPr, "overflowPunct", "1")
            set_ppr_onoff(pPr, "autoSpaceDE", "1")
            set_ppr_onoff(pPr, "autoSpaceDN", "1")
            patched_prose += 1

            if clean_spaces:
                for r in p.runs:
                    if r.text and not is_monospace_run(r):
                        new_t = clean_prose_text(r.text)
                        if new_t != r.text:
                            r.text = new_t
                            cleaned_runs += 1

    spacers_fixed = fix_table_spacers_in_doc(doc, skip_set=top_set) if fix_table_spacers else 0

    doc.save(out_path)
    dir_rm, doc_fix, st_fix, set_fix = finalize_docx_zip(out_path, fix_url_wrap=fix_url_wrap)
    print(
        f"[OK] Saved: {out_path}\n"
        f"     patched_prose={patched_prose} (wordWrap0={use_wordwrap0}), patched_refs={patched_refs}, "
        f"cleaned_runs={cleaned_runs}, table_spacers_fixed={spacers_fixed}, "
        f"zip_dirs_removed={dir_rm}, doc_nodes_reordered={doc_fix}, "
        f"styles_reordered={st_fix}, settings_fixed={set_fix}"
    )


def main():
    ap = argparse.ArgumentParser(description="Fix CJK/Latin line-wrap spacing, References alignment, and OOXML compliance in a .docx file.")
    ap.add_argument("--input", "-i", required=True, help="Input .docx path")
    ap.add_argument("--output", "-o", help="Output .docx path (required unless --in-place)")
    ap.add_argument("--in-place", action="store_true", help="Overwrite input file in place")
    ap.add_argument("--min-chars", type=int, default=24, help="Min char length to treat a paragraph as prose (default: 24)")
    ap.add_argument("--no-clean-spaces", action="store_true", help="Do not modify spaces inside runs")
    ap.add_argument("--no-wordwrap0", action="store_true", help="Keep Latin word boundaries intact (recommended for formal theses)")
    ap.add_argument("--skip-top-paras", type=int, default=0, help="Skip first N top-level paragraphs (e.g. cover)")
    ap.add_argument("--fix-url-wrap", action="store_true", help="Set characterSpacingControl=doNotCompress so hyphenated URLs wrap cleanly")
    ap.add_argument("--fix-refs", action="store_true", help="Unify [N] References with hanging tab stop, JUSTIFY, and snapToGrid=0")
    ap.add_argument("--ref-indent-pt", type=float, default=21.0, help="Hanging indent & tab stop for References (default: 21.0 pt)")
    ap.add_argument("--ref-line-pt", type=float, default=17.2, help="Exact line spacing for References (default: 17.2 pt)")
    ap.add_argument("--ref-space-after-pt", type=float, default=6.8, help="Space after each Reference entry (default: 6.8 pt)")
    ap.add_argument("--fix-table-spacers", action="store_true", help="Shrink grid-snapped empty paragraphs right after tables to exact 6pt")
    args = ap.parse_args()

    out_path = args.input if args.in_place else args.output
    if not out_path:
        ap.error("Provide --output or --in-place.")
    process_docx(
        args.input,
        out_path,
        min_chars=args.min_chars,
        clean_spaces=not args.no_clean_spaces,
        skip_top_paras=args.skip_top_paras,
        use_wordwrap0=not args.no_wordwrap0,
        fix_url_wrap=args.fix_url_wrap,
        fix_refs=args.fix_refs,
        ref_indent_pt=args.ref_indent_pt,
        ref_line_pt=args.ref_line_pt,
        ref_space_after_pt=args.ref_space_after_pt,
        fix_table_spacers=args.fix_table_spacers,
    )


if __name__ == "__main__":
    main()
