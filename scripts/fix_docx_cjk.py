# -*- coding: utf-8 -*-
"""通用中文/中英混排 DOCX 一键排版与 OOXML 规范修复脚本。

功能：
1. 对符合条件的长正文与表格说明单元格写入原生 OOXML 中文排版属性：
   - JUSTIFY 两端对齐 + w:wordWrap="0"（允许西文在单词中间换行，根治行尾假空白与行内巨缝）
   - w:kinsoku="1"、w:overflowPunct="1"、w:autoSpaceDE="1"、w:autoSpaceDN="1"
   - 严格按 ECMA-376 CT_PPr 顺序插入，不破坏 XSD 校验，且不写入任何零宽/不可见字符
2. 可选清理同一 run 内中英文/中数字边界多余手工普通空格（保留编号 '1. ' 与图注 '图1-1 '）
3. 修复 word/styles.xml 子元素顺序（CT_Style），清理 word/settings.xml 废弃的 <w:uiCompat97To2003/>，
   并移除 ZIP 空目录条目（*/），确保通过严格 OOXML XSD 校验。

用法示例：
  python fix_docx_cjk.py --input report.docx --output report_fixed.docx
  python fix_docx_cjk.py --input report.docx --in-place --min-chars 22
"""
import argparse
import os
import re
import zipfile
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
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
    # 跳过封面下划线类的大量连续空格
    if re.search(r" {4,}", text):
        return text
    # 保留图注/表注开头的 '图1-1 ' 或 '表2-1 '
    prefix = ""
    rest = text
    m = re.match(r"^((?:图|表)\d+-\d+ |\d+\. )", text)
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


def is_prose_paragraph(p, min_chars=24):
    """判断段落是否属于需要施加两端对齐 + wordWrap=0 的正文/说明段落（跳过封面、标题、居中图注、空行）。"""
    txt = p.text.strip()
    if len(txt) < min_chars:
        return False
    # 跳过居中/右对齐段落（通常是封面、图注、表注、落款）
    if p.alignment in (WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT):
        return False
    # 跳过明显是标题或图/表注的行
    if re.match(r"^(第[一二三四五六七八九十\d]+[章节]|[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）|图\d+-\d+|表\d+-\d+)", txt):
        return False
    # 跳过含纯图片的段落
    if p._element.xpath(".//*[local-name()='drawing' or local-name()='pict']"):
        return False
    # 至少包含中文字符
    if not re.search(r"[\u4e00-\u9fff]", txt):
        return False
    return True


def iter_all_paragraphs(container, seen_tcs):
    for p in container.paragraphs:
        yield p
    for tbl in container.tables:
        for row in tbl.rows:
            for cell in row.cells:
                # Hold lxml element ref directly (never id(), which CPython reuses after GC)
                if cell._tc in seen_tcs:
                    continue
                seen_tcs.add(cell._tc)
                yield from iter_all_paragraphs(cell, seen_tcs)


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


_TCMAR_ORDER = {name: idx for idx, name in enumerate(["top", "left", "start", "bottom", "right", "end"])}
_BORDER_ORDER = {name: idx for idx, name in enumerate(["top", "left", "start", "bottom", "right", "end", "insideH", "insideV", "tl2br", "tr2bl"])}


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
    # Ensure <w:shd> always carries required w:val attribute per OOXML CT_Shd
    for shd in root.iter(f"{{{W_NS}}}shd"):
        if f"{{{W_NS}}}val" not in shd.attrib:
            shd.set(f"{{{W_NS}}}val", "clear")
            n += 1
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), n


def repair_styles_xml(raw_bytes):
    root = etree.fromstring(raw_bytes)
    changed = _sort_children_by_order(root, "style", _STYLE_ORDER)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), changed


def repair_settings_xml(raw_bytes):
    root = etree.fromstring(raw_bytes)
    removed = 0
    for el in list(root.findall(f"{{{W_NS}}}uiCompat97To2003")):
        root.remove(el)
        removed += 1
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), removed


def finalize_docx_zip(docx_path):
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
                data, settings_fixed = repair_settings_xml(data)
            zout.writestr(item, data)
    os.replace(tmp_path, docx_path)
    return dir_removed, doc_fixed, styles_fixed, settings_fixed


def process_docx(in_path, out_path, min_chars=24, clean_spaces=True, skip_top_paras=0):
    doc = docx.Document(in_path)
    seen_tcs = set()
    patched_wrap = 0
    cleaned_runs = 0

    top_set = set(p._p for p in doc.paragraphs[:skip_top_paras])
    for p in iter_all_paragraphs(doc, seen_tcs):
        if p._p in top_set:
            continue
        pPr = p._p.get_or_add_pPr()
        if is_prose_paragraph(p, min_chars=min_chars):
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            set_ppr_onoff(pPr, "kinsoku", "1")
            set_ppr_onoff(pPr, "wordWrap", "0")
            set_ppr_onoff(pPr, "overflowPunct", "1")
            set_ppr_onoff(pPr, "autoSpaceDE", "1")
            set_ppr_onoff(pPr, "autoSpaceDN", "1")
            patched_wrap += 1

            if clean_spaces:
                for r in p.runs:
                    if r.text:
                        new_t = clean_prose_text(r.text)
                        if new_t != r.text:
                            r.text = new_t
                            cleaned_runs += 1

    doc.save(out_path)
    dir_rm, doc_fix, st_fix, set_fix = finalize_docx_zip(out_path)
    print(
        f"[OK] Saved: {out_path}\n"
        f"     patched_prose_paras={patched_wrap}, cleaned_runs={cleaned_runs}, "
        f"zip_dirs_removed={dir_rm}, doc_nodes_reordered={doc_fix}, "
        f"styles_reordered={st_fix}, uiCompat_removed={set_fix}"
    )


def main():
    ap = argparse.ArgumentParser(description="Fix CJK/Latin line-wrap spacing and OOXML compliance in a .docx file.")
    ap.add_argument("--input", "-i", required=True, help="Input .docx path")
    ap.add_argument("--output", "-o", help="Output .docx path (required unless --in-place)")
    ap.add_argument("--in-place", action="store_true", help="Overwrite input file in place")
    ap.add_argument("--min-chars", type=int, default=24, help="Min char length to treat a paragraph as prose (default: 24)")
    ap.add_argument("--no-clean-spaces", action="store_true", help="Do not modify spaces inside runs")
    ap.add_argument("--skip-top-paras", type=int, default=0, help="Skip first N top-level paragraphs (e.g. cover)")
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
    )


if __name__ == "__main__":
    main()
