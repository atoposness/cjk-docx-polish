# -*- coding: utf-8 -*-
"""通用中文/中英混排 DOCX 一键排版、图片段矫正、OMML 兼容与 OOXML 规范修复脚本（v4.0.0）。

功能：
1. 受众场景一键预设（--preset {thesis,report,b2b,c2c}）：按学位论文、技术实验报告、B端商业方案/标书、C端产品手册自动装配最优修复组合；
2. 对符合条件的长正文与表格说明单元格写入原生 OOXML 中文排版属性：
   - JUSTIFY 两端对齐 + kinsoku="1" + overflowPunct="1" + autoSpaceDE="1" + autoSpaceDN="1"
   - 支持 --no-wordwrap0（面向学位论文/B端/C端：仅靠清理中英边界手工空格 + 原生微距，不机械撕裂 SSH/IP/表5-1 等短缩写）
     或默认写入 w:wordWrap="0"（面向密集长代码标识符的课程实验报告）
   - 自动识别以长 URN/命名空间/URL 开头的短列表项并保持左对齐，防止强行两端对齐产生 12pt+ 拉伸大河
   - 严格按 ECMA-376 CT_PPr 顺序插入，不写入任何零宽/不可见字符
3. 清理同一 run 内中英文/中数字边界多余手工普通空格（保留编号 '1. ' 与图注 '图1-1 '、对称保留二元运算符空格，跳过等宽代码 run）
4. 可选修复参考文献段落（--fix-refs）：统一 [N]\\t正文 悬挂制表符（默认 21pt）、中英文统一两端对齐、
   关闭 snapToGrid 并设精确行距/段后距，根治中英混排右端参差与序号回行错位
5. 可选修复表后被文档网格撑大的空白隔离段（--fix-table-spacers）：设为 snapToGrid="0" + 精确 6pt 高度
6. 可选修复图片宿主段落（--fix-image-paras）：强制单倍行距（line="240" lineRule="auto"）、snapToGrid="0"、
   清除继承的首行缩进（firstLine="0" 防图片右偏）、紧跟图注时补齐 keepNext="1"（防图与图注跨页分离），
   根治图片继承 1.5 倍行距被上方撑出 50% 隐形大空白的通病
7. 可选修复旧 .doc 模板 compressPunctuation 导致的 URL 整条踢行（--fix-url-wrap -> doNotCompress）
8. 可选修复 OMML 公式跨套件缺字（--fix-omml）：将 Cambria Math 数学斜体 (<m:sty m:val="i"/> / 默认斜体)
   无损转换为原生正常文本模式 (<m:rPr><m:nor/></m:rPr>) + Times New Roman（仅对变量加 <w:i/><w:iCs/>），
   彻底根治 WPS/阅读器将 OMML 斜体映射到 SMP 码位导致的 [?] 缺字方框与 PDF 空 CMap 问题；
   并在默认 XML 终态净化中自动清除 WPS COM 在 <m:nor/> 下违规注入的互斥 <m:sty>/<m:scr>/<m:lit>
9. 可选净化文档元数据与 WPS 追踪指纹（--sanitize-metadata）：重写干净的 docProps/core.xml 与 app.xml，
   安全移除 docProps/custom.xml（含 [Content_Types].xml 与 _rels/.rels 联动清理），并支持统一 ZIP 条目时间戳
10. 修复 word/document.xml 与 word/styles.xml 子元素顺序、补齐 <w:shd w:val="clear"/>、
    移除 word/settings.xml 废弃的 <w:uiCompat97To2003/>，清除 ZIP 空目录条目，通过内存 BytesIO 一次落盘规避 Windows 文件锁冲突。

用法示例：
  python fix_docx_cjk.py --input thesis.docx --output thesis_fixed.docx --preset thesis
  python fix_docx_cjk.py --input proposal.docx --output proposal_fixed.docx --preset b2b --author "项目组"
  python fix_docx_cjk.py --input report.docx --output report_fixed.docx --preset report
"""
import argparse
import datetime
import io
import re
import zipfile
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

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

_RPR_ORDER = {
    name: idx
    for idx, name in enumerate([
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
        "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
        "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
        "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
        "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
        "eastAsianLayout", "specVanish", "oMath", "rPrChange",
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
    # Strip space between CJK and ASCII/alnum/unary signs glued to a token (e.g. +30, -1, /interface),
    # while preserving symmetric spacing around binary operators flanked by spaces (e.g. 主机 + 3 个, 通常 > 18 GB).
    s = re.sub(
        r"([\u4e00-\u9fff])[ ]+(?:([A-Za-z0-9_\.\'\[])|([+\-≥≤×/<>~](?=[A-Za-z0-9_.])))",
        lambda m: m.group(1) + (m.group(2) or m.group(3)),
        s,
    )
    s = re.sub(r"([A-Za-z0-9_\)\]\'\"%])[ ]+([\u4e00-\u9fff])", r"\1\2", s)
    s = re.sub(r"([①②③④⑤⑥⑦⑧⑨⑩])[ ]+", r"\1", s)
    s = re.sub(r"[ ]+([，。；：！？、）])", r"\1", s)
    s = re.sub(r"([（])[ ]+", r"\1", s)
    s = re.sub(r"[ ]*→[ ]*", "→", s)
    s = re.sub(r"(图|表)[ ]+(\d+-\d+)", r"\1\2", s)
    return prefix + s


def is_reference_paragraph(p):
    return bool(re.match(r"^\[\d+\][\s\t]+\S", p.text.strip()))


def is_long_token_list_item(p):
    """Detect bullet/list items dominated by long unbreakable URN/namespace/URL paths that stretch badly under JUSTIFY."""
    txt = p.text.strip()
    if len(txt) > 120:
        return False
    return bool(re.match(r"^(?:[•·\-]\s*)?(?:urn:[A-Za-z0-9:._\-]+|https?://\S+|/[A-Za-z0-9_\-\[\]=/]+)", txt))


def is_prose_paragraph(p, min_chars=24):
    """判断段落是否属于需要施加中文混排两端对齐的正文/说明段落（跳过封面、标题、居中图注、参考文献、长 URN 列表、空行）。"""
    txt = p.text.strip()
    if len(txt) < min_chars:
        return False
    if p.alignment in (WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT):
        return False
    if is_reference_paragraph(p):
        return False
    if is_long_token_list_item(p):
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


def fix_image_paragraphs_in_doc(doc, skip_set=None):
    """修复正文图片宿主段落：强制单倍行距 + snapToGrid=0 + 清除首行缩进 + 紧邻图注时加 keepNext。"""
    body = doc.element.body
    children = list(body)
    fixed = 0
    skip_set = skip_set or set()
    has_multi_sec = len(body.xpath(".//*[local-name()='sectPr']")) > 1
    past_cover = not has_multi_sec

    for idx, el in enumerate(children):
        if not past_cover:
            ppr_c = el.find(qn("w:pPr")) if el.tag == qn("w:p") else None
            if ppr_c is not None and ppr_c.find(qn("w:sectPr")) is not None:
                past_cover = True
            continue
        if el.tag != qn("w:p") or el in skip_set:
            continue
        has_draw = bool(el.xpath(".//*[local-name()='drawing' or local-name()='pict']"))
        if not has_draw:
            continue
        # Only fix standalone figure paragraphs (not inline icon inside a long prose line)
        txt = "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()
        if len(txt) > 12:
            continue

        pPr = el.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            el.insert(0, pPr)

        changed = False
        snap = pPr.find(qn("w:snapToGrid"))
        if snap is None or snap.get(qn("w:val")) != "0":
            set_ppr_onoff(pPr, "snapToGrid", "0")
            changed = True

        sp = pPr.find(qn("w:spacing"))
        cur_line = sp.get(qn("w:line")) if sp is not None else None
        cur_rule = sp.get(qn("w:lineRule")) if sp is not None else None
        if sp is None or cur_rule != "auto" or cur_line != "240":
            before_val = sp.get(qn("w:before")) if (sp is not None and sp.get(qn("w:before")) is not None) else "80"
            after_val = sp.get(qn("w:after")) if (sp is not None and sp.get(qn("w:after")) is not None) else "40"
            sp_new = OxmlElement("w:spacing")
            sp_new.set(qn("w:before"), before_val)
            sp_new.set(qn("w:after"), after_val)
            sp_new.set(qn("w:line"), "240")
            sp_new.set(qn("w:lineRule"), "auto")
            insert_ordered(pPr, sp_new, _PPR_ORDER)
            changed = True

        ind = pPr.find(qn("w:ind"))
        fl = ind.get(qn("w:firstLine")) if ind is not None else None
        flc = ind.get(qn("w:firstLineChars")) if ind is not None else None
        if ind is None or fl != "0" or (flc is not None and flc != "0"):
            ind_new = OxmlElement("w:ind")
            if ind is not None:
                for k, v in ind.attrib.items():
                    if k not in (qn("w:firstLine"), qn("w:firstLineChars")):
                        ind_new.set(k, v)
            ind_new.set(qn("w:firstLine"), "0")
            insert_ordered(pPr, ind_new, _PPR_ORDER)
            changed = True

        # Keep image bound to its immediately following figure caption
        nxt_txt = ""
        for j in range(idx + 1, min(idx + 3, len(children))):
            if children[j].tag != qn("w:p"):
                break
            cand = "".join(t.text or "" for t in children[j].iter(qn("w:t"))).strip()
            if cand:
                nxt_txt = cand
                break
        if re.match(r"^(?:图\s*\d+|Figure\s+\d+|Fig\.\s*\d+)", nxt_txt, re.IGNORECASE):
            kn = pPr.find(qn("w:keepNext"))
            if kn is None or kn.get(qn("w:val")) == "0":
                set_ppr_onoff(pPr, "keepNext", "1")
                changed = True

        if changed:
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


def _repair_omml_nodes(root, convert_to_nor_tnr=False):
    """Sanitize OMML <m:rPr> conflicts (XSD) and optionally convert Cambria Math italic runs to <m:nor/> + Times New Roman."""
    changed = 0
    for mr in root.iter(f"{{{M_NS}}}r"):
        mrpr = mr.find(f"{{{M_NS}}}rPr")
        if convert_to_nor_tnr:
            orig_sty = mrpr.find(f"{{{M_NS}}}sty") if mrpr is not None else None
            orig_sty_val = orig_sty.get(f"{{{M_NS}}}val") if orig_sty is not None else None
            had_nor = mrpr is not None and mrpr.find(f"{{{M_NS}}}nor") is not None
            txt = "".join(t.text or "" for t in mr.iter(f"{{{M_NS}}}t")).strip()
            # Infer italic intent: originally math-italic (omitted sty or sty='i'/'bi') on alphabetic/Greek variable
            wants_italic = (
                (not had_nor)
                and orig_sty_val in (None, "i", "bi")
                and bool(re.search(r"[A-Za-z\u03b1-\u03c9]", txt))
            )

            if mrpr is None:
                mrpr = etree.Element(f"{{{M_NS}}}rPr")
                mr.insert(0, mrpr)
            if mrpr.find(f"{{{M_NS}}}nor") is None:
                mrpr.insert(0, etree.Element(f"{{{M_NS}}}nor"))
                changed += 1
            for bad in ("sty", "scr", "lit"):
                for bad_el in list(mrpr.findall(f"{{{M_NS}}}{bad}")):
                    mrpr.remove(bad_el)
                    changed += 1

            wrpr = mr.find(f"{{{W_NS}}}rPr")
            if wrpr is None:
                wrpr = etree.Element(f"{{{W_NS}}}rPr")
                mr.insert(1, wrpr)
            rf = wrpr.find(f"{{{W_NS}}}rFonts")
            if rf is None:
                rf = etree.Element(f"{{{W_NS}}}rFonts")
                wrpr.insert(0, rf)
            for attr in ("ascii", "hAnsi", "cs"):
                if rf.get(f"{{{W_NS}}}{attr}") != "Times New Roman":
                    rf.set(f"{{{W_NS}}}{attr}", "Times New Roman")
                    changed += 1
            if wants_italic:
                for itag in ("i", "iCs"):
                    if wrpr.find(f"{{{W_NS}}}{itag}") is None:
                        wrpr.append(etree.Element(f"{{{W_NS}}}{itag}"))
                        changed += 1
            # Reorder w:rPr children strictly per CT_RPr
            children = list(wrpr)
            children_sorted = sorted(children, key=lambda c: _RPR_ORDER.get(c.tag.split("}")[-1], 999))
            if children != children_sorted:
                for c in children:
                    wrpr.remove(c)
                for c in children_sorted:
                    wrpr.append(c)
                changed += 1
        elif mrpr is not None and mrpr.find(f"{{{M_NS}}}nor") is not None:
            # Always strip mutually-exclusive <m:sty>/<m:scr>/<m:lit> injected by WPS/Word COM under <m:nor/>
            for bad in ("sty", "scr", "lit"):
                for bad_el in list(mrpr.findall(f"{{{M_NS}}}{bad}")):
                    mrpr.remove(bad_el)
                    changed += 1
    return changed


def repair_document_xml(raw_bytes, fix_omml=False):
    root = etree.fromstring(raw_bytes)
    n = 0
    n += _sort_children_by_order(root, "pPr", _PPR_ORDER)
    n += _sort_children_by_order(root, "rPr", _RPR_ORDER)
    n += _sort_children_by_order(root, "tblPr", _TBLPR_ORDER)
    n += _sort_children_by_order(root, "tcPr", _TCPR_ORDER)
    n += _sort_children_by_order(root, "tcMar", _TCMAR_ORDER)
    n += _sort_children_by_order(root, "tblCellMar", _TCMAR_ORDER)
    n += _sort_children_by_order(root, "tblBorders", _BORDER_ORDER)
    n += _sort_children_by_order(root, "tcBorders", _BORDER_ORDER)
    n += _repair_omml_nodes(root, convert_to_nor_tnr=fix_omml)
    for shd in root.iter(f"{{{W_NS}}}shd"):
        if f"{{{W_NS}}}val" not in shd.attrib:
            shd.set(f"{{{W_NS}}}val", "clear")
            n += 1
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), n


def repair_styles_xml(raw_bytes):
    root = etree.fromstring(raw_bytes)
    changed = _sort_children_by_order(root, "style", _STYLE_ORDER)
    changed += _sort_children_by_order(root, "pPr", _PPR_ORDER)
    changed += _sort_children_by_order(root, "rPr", _RPR_ORDER)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), changed


def repair_settings_xml(raw_bytes, fix_url_wrap=False):
    root = etree.fromstring(raw_bytes)
    changed = 0
    for el in list(root.findall(f"{{{W_NS}}}uiCompat97To2003")):
        root.remove(el)
        changed += 1
    for z_el in root.findall(f"{{{W_NS}}}zoom"):
        if f"{{{W_NS}}}percent" not in z_el.attrib:
            z_el.set(f"{{{W_NS}}}percent", "100")
            changed += 1
    if fix_url_wrap:
        csc = root.find(f"{{{W_NS}}}characterSpacingControl")
        if csc is not None and csc.get(f"{{{W_NS}}}val") != "doNotCompress":
            csc.set(f"{{{W_NS}}}val", "doNotCompress")
            changed += 1
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), changed


def _build_clean_core_xml(author="", title="", created_iso=None, modified_iso=None):
    now_iso = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    c_iso = created_iso or now_iso
    m_iso = modified_iso or now_iso
    esc = lambda s: (s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<cp:coreProperties '
        'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f'<dc:title>{esc(title)}</dc:title>'
        f'<dc:creator>{esc(author)}</dc:creator>'
        f'<cp:lastModifiedBy>{esc(author)}</cp:lastModifiedBy>'
        '<cp:revision>1</cp:revision>'
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{esc(c_iso)}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{esc(m_iso)}</dcterms:modified>'
        '</cp:coreProperties>'
    )
    return xml.encode("utf-8")


def _build_clean_app_xml():
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        '<Template>Normal.dotm</Template>'
        '<Application>Microsoft Office Word</Application>'
        '<DocSecurity>0</DocSecurity>'
        '<ScaleCrop>false</ScaleCrop>'
        '<LinksUpToDate>false</LinksUpToDate>'
        '<SharedDoc>false</SharedDoc>'
        '<HyperlinksChanged>false</HyperlinksChanged>'
        '<AppVersion>16.0000</AppVersion>'
        '</Properties>'
    )
    return xml.encode("utf-8")


def _prune_custom_xml_refs(raw_bytes, is_rels=False):
    root = etree.fromstring(raw_bytes)
    changed = 0
    if is_rels:
        for rel in list(root.findall(f"{{{R_NS}}}Relationship")):
            if "custom.xml" in (rel.get("Target") or ""):
                root.remove(rel)
                changed += 1
    else:
        for ov in list(root.findall(f"{{{CT_NS}}}Override")):
            if "custom.xml" in (ov.get("PartName") or ""):
                root.remove(ov)
                changed += 1
    if not changed:
        return raw_bytes
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def finalize_docx_zip(
    src_zip,
    out_path,
    fix_url_wrap=False,
    fix_omml=False,
    sanitize_metadata=False,
    author="",
    title="",
    created_iso=None,
    modified_iso=None,
    zip_dt=None,
):
    dir_removed = 0
    doc_fixed = 0
    styles_fixed = 0
    settings_fixed = 0
    meta_sanitized = 0
    out_buf = io.BytesIO()
    with zipfile.ZipFile(src_zip, "r") as zin, zipfile.ZipFile(
        out_buf, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            if item.filename.endswith("/"):
                dir_removed += 1
                continue
            if sanitize_metadata and item.filename == "docProps/custom.xml":
                meta_sanitized += 1
                continue
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                data, doc_fixed = repair_document_xml(data, fix_omml=fix_omml)
            elif item.filename == "word/styles.xml":
                data, styles_fixed = repair_styles_xml(data)
            elif item.filename == "word/settings.xml":
                data, settings_fixed = repair_settings_xml(data, fix_url_wrap=fix_url_wrap)
            elif sanitize_metadata and item.filename == "docProps/core.xml":
                data = _build_clean_core_xml(author=author, title=title, created_iso=created_iso, modified_iso=modified_iso)
                meta_sanitized += 1
            elif sanitize_metadata and item.filename == "docProps/app.xml":
                data = _build_clean_app_xml()
                meta_sanitized += 1
            elif sanitize_metadata and item.filename == "[Content_Types].xml":
                data = _prune_custom_xml_refs(data, is_rels=False)
            elif sanitize_metadata and item.filename == "_rels/.rels":
                data = _prune_custom_xml_refs(data, is_rels=True)

            out_info = zipfile.ZipInfo(item.filename)
            out_info.compress_type = zipfile.ZIP_DEFLATED
            out_info.date_time = zip_dt if zip_dt is not None else item.date_time
            zout.writestr(out_info, data)
    with open(out_path, "wb") as fout:
        fout.write(out_buf.getvalue())
    return dir_removed, doc_fixed, styles_fixed, settings_fixed, meta_sanitized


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
    fix_image_paras=False,
    fix_omml=False,
    sanitize_metadata=False,
    author="",
    title="",
    created_iso=None,
    modified_iso=None,
    zip_dt=None,
):
    doc = docx.Document(in_path)
    seen_tcs = set()
    patched_prose = 0
    patched_refs = 0
    patched_urn_lists = 0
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
        if is_long_token_list_item(p) and p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            patched_urn_lists += 1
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
    img_paras_fixed = fix_image_paragraphs_in_doc(doc, skip_set=top_set) if fix_image_paras else 0

    raw_buf = io.BytesIO()
    doc.save(raw_buf)
    raw_buf.seek(0)
    dir_rm, doc_fix, st_fix, set_fix, meta_fix = finalize_docx_zip(
        raw_buf,
        out_path,
        fix_url_wrap=fix_url_wrap,
        fix_omml=fix_omml,
        sanitize_metadata=sanitize_metadata,
        author=author,
        title=title,
        created_iso=created_iso,
        modified_iso=modified_iso,
        zip_dt=zip_dt,
    )
    print(
        f"[OK] Saved: {out_path}\n"
        f"     patched_prose={patched_prose} (wordWrap0={use_wordwrap0}), patched_refs={patched_refs}, "
        f"urn_lists_left={patched_urn_lists}, cleaned_runs={cleaned_runs}, table_spacers_fixed={spacers_fixed}, "
        f"img_paras_fixed={img_paras_fixed}, zip_dirs_removed={dir_rm}, doc_nodes_fixed={doc_fix} (fix_omml={fix_omml}), "
        f"styles_reordered={st_fix}, settings_fixed={set_fix}, metadata_sanitized={meta_fix}"
    )


def _parse_zip_date(date_str):
    if not date_str:
        return None
    dt = datetime.datetime.strptime(date_str.strip(), "%Y-%m-%d %H:%M:%S")
    return (dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second)


PRESETS = {
    "thesis": {
        "no_wordwrap0": True,
        "fix_url_wrap": True,
        "fix_refs": True,
        "fix_table_spacers": True,
        "fix_image_paras": True,
        "fix_omml": True,
        "sanitize_metadata": False,
    },
    "report": {
        "no_wordwrap0": False,
        "fix_url_wrap": True,
        "fix_refs": False,
        "fix_table_spacers": True,
        "fix_image_paras": True,
        "fix_omml": True,
        "sanitize_metadata": False,
    },
    "b2b": {
        "no_wordwrap0": True,
        "fix_url_wrap": True,
        "fix_refs": False,
        "fix_table_spacers": True,
        "fix_image_paras": True,
        "fix_omml": True,
        "sanitize_metadata": True,
    },
    "c2c": {
        "no_wordwrap0": True,
        "fix_url_wrap": True,
        "fix_refs": False,
        "fix_table_spacers": True,
        "fix_image_paras": True,
        "fix_omml": False,
        "sanitize_metadata": False,
    },
}


def main():
    ap = argparse.ArgumentParser(description="Fix CJK/Latin line-wrap spacing, image paragraphs, OMML WPS glyphs, References, metadata, and OOXML compliance (v4.0.0).")
    ap.add_argument("--input", "-i", required=True, help="Input .docx path")
    ap.add_argument("--output", "-o", help="Output .docx path (required unless --in-place)")
    ap.add_argument("--in-place", action="store_true", help="Overwrite input file in place")
    ap.add_argument("--preset", choices=sorted(PRESETS.keys()), default=None, help="Audience preset: thesis (学位论文), report (实验/技术报告), b2b (企业方案/标书), c2c (C端产品手册)")
    ap.add_argument("--min-chars", type=int, default=24, help="Min char length to treat a paragraph as prose (default: 24)")
    ap.add_argument("--no-clean-spaces", action="store_true", help="Do not modify spaces inside runs")
    ap.add_argument("--no-wordwrap0", action="store_true", help="Keep Latin word boundaries intact (recommended for formal theses / B2B / C2C)")
    ap.add_argument("--allow-wordwrap0", action="store_true", help="Explicitly allow w:wordWrap=0 even when --preset disables it")
    ap.add_argument("--skip-top-paras", type=int, default=0, help="Skip first N top-level paragraphs (e.g. cover)")
    ap.add_argument("--fix-url-wrap", action="store_true", help="Set characterSpacingControl=doNotCompress so hyphenated URLs wrap cleanly")
    ap.add_argument("--fix-refs", action="store_true", help="Unify [N] References with hanging tab stop, JUSTIFY, and snapToGrid=0")
    ap.add_argument("--ref-indent-pt", type=float, default=21.0, help="Hanging indent & tab stop for References (default: 21.0 pt)")
    ap.add_argument("--ref-line-pt", type=float, default=17.2, help="Exact line spacing for References (default: 17.2 pt)")
    ap.add_argument("--ref-space-after-pt", type=float, default=6.8, help="Space after each Reference entry (default: 6.8 pt)")
    ap.add_argument("--fix-table-spacers", action="store_true", help="Shrink grid-snapped empty paragraphs right after tables to exact 6pt")
    ap.add_argument("--fix-image-paras", action="store_true", help="Fix image paragraphs: single line spacing (240 auto), snapToGrid=0, firstLine=0, keepNext=1 before captions")
    ap.add_argument("--fix-omml", action="store_true", help="Convert OMML Cambria Math italic runs to <m:nor/> + Times New Roman to prevent WPS [?] tofu boxes")
    ap.add_argument("--sanitize-metadata", action="store_true", help="Sanitize docProps/core.xml & app.xml and cleanly drop WPS docProps/custom.xml")
    ap.add_argument("--author", default="", help="Author name for core.xml when --sanitize-metadata is enabled")
    ap.add_argument("--title", default="", help="Document title for core.xml when --sanitize-metadata is enabled")
    ap.add_argument("--created", default=None, help="ISO-8601 UTC created timestamp (e.g. 2029-03-15T12:00:00Z)")
    ap.add_argument("--modified", default=None, help="ISO-8601 UTC modified timestamp (e.g. 2029-04-20T06:30:00Z)")
    ap.add_argument("--zip-date", default=None, help="Override DOCX ZIP entry timestamp ('YYYY-MM-DD HH:MM:SS')")
    args = ap.parse_args()

    out_path = args.input if args.in_place else args.output
    if not out_path:
        ap.error("Provide --output or --in-place.")

    cfg = PRESETS.get(args.preset, {}) if args.preset else {}
    no_wordwrap0 = (args.no_wordwrap0 or cfg.get("no_wordwrap0", False)) and not args.allow_wordwrap0
    fix_url_wrap = args.fix_url_wrap or cfg.get("fix_url_wrap", False)
    fix_refs = args.fix_refs or cfg.get("fix_refs", False)
    fix_table_spacers = args.fix_table_spacers or cfg.get("fix_table_spacers", False)
    fix_image_paras = args.fix_image_paras or cfg.get("fix_image_paras", False)
    fix_omml = args.fix_omml or cfg.get("fix_omml", False)
    sanitize_metadata = args.sanitize_metadata or cfg.get("sanitize_metadata", False)

    process_docx(
        args.input,
        out_path,
        min_chars=args.min_chars,
        clean_spaces=not args.no_clean_spaces,
        skip_top_paras=args.skip_top_paras,
        use_wordwrap0=not no_wordwrap0,
        fix_url_wrap=fix_url_wrap,
        fix_refs=fix_refs,
        ref_indent_pt=args.ref_indent_pt,
        ref_line_pt=args.ref_line_pt,
        ref_space_after_pt=args.ref_space_after_pt,
        fix_table_spacers=fix_table_spacers,
        fix_image_paras=fix_image_paras,
        fix_omml=fix_omml,
        sanitize_metadata=sanitize_metadata,
        author=args.author,
        title=args.title,
        created_iso=args.created,
        modified_iso=args.modified,
        zip_dt=_parse_zip_date(args.zip_date),
    )


if __name__ == "__main__":
    main()
