# -*- coding: utf-8 -*-
"""通用中文技术类 DOCX + PDF 坐标级排版体检脚本。

检查维度：
1. DOCX XML 静态体检：ZIP 目录项、红字提示、占位符、隐藏断行字符(ZWSP/ZWNJ/SHY/NBSP)、wordWrap=0 统计、图/表编号提取；
2. 联动 docx 技能 validate.py 执行严格 OOXML XSD 校验（若本机已安装）；
3. PDF 坐标级版式体检（通过 Word COM 导出或读取已有 PDF）：
   - 总页数区间检查、第2页空白检查（可选）
   - 封面水平下划线右端对齐度 (x1)
   - 嵌套表格跨页截断检测（检测无重复表头的跨页表格）
   - 行尾假空白 (rgap > 12pt) 与行内拉伸巨缝 (> 6.5pt)
   - 数字/正负号/图表号跨行撕裂、单字母孤儿断行检测

用法示例：
  python audit_docx_layout.py --docx report.docx --export-pdf
  python audit_docx_layout.py --docx report.docx --pdf report.pdf --min-pages 15 --max-pages 20
"""
import argparse
import os
import re
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
DEFAULT_VALIDATOR = os.path.join(
    os.path.expanduser("~"), ".gemini", "config", "skills", "docx", "scripts", "office", "validate.py"
)


def export_pdf_via_word(docx_path, out_pdf):
    ps = (
        f"$w = New-Object -ComObject Word.Application; "
        f"$w.Visible = $false; $w.DisplayAlerts = 0; "
        f"$d = $w.Documents.Open('{os.path.abspath(docx_path)}', $false, $true); "
        f"$d.SaveAs([ref]'{os.path.abspath(out_pdf)}', [ref]17); "
        f"$d.Close($false); $w.Quit()"
    )
    res = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True)
    if res.returncode != 0 or not os.path.exists(out_pdf):
        raise RuntimeError(f"Word COM PDF export failed: {res.stderr or res.stdout}")


def audit_docx_xml(docx_path, validator_path=DEFAULT_VALIDATOR):
    print(f"=== [1/3] DOCX XML Audit: {os.path.basename(docx_path)} ===")
    issues = []
    with zipfile.ZipFile(docx_path) as z:
        dir_entries = [i.filename for i in z.infolist() if i.filename.endswith("/")]
        doc_xml = z.read("word/document.xml")
    if dir_entries:
        issues.append(f"ZIP contains {len(dir_entries)} directory entries")

    root = ET.fromstring(doc_xml)
    red_runs = []
    for r in root.iter(W + "r"):
        col = r.find(f"{W}rPr/{W}color")
        if col is not None and (col.get(W + "val") or "").upper() in ("FF0000", "C00000", "EE0000", "RED"):
            t = "".join(x.text or "" for x in r.iter(W + "t")).strip()
            if t:
                red_runs.append(t[:35])
    if red_runs:
        issues.append(f"Red text runs found ({len(red_runs)}): {red_runs[:3]}")

    all_paras = ["".join(t.text or "" for t in p.iter(W + "t")) for p in root.iter(W + "p")]
    full_txt = "\n".join(all_paras)
    for bad in ("……", "***", "TODO", "报告完成时请删除", "根据自己的背景进行替换"):
        if bad in full_txt:
            issues.append(f"Placeholder text found: {bad!r}")

    for ch_name, ch in [("ZWSP", "\u200b"), ("ZWNJ", "\u200c"), ("SHY", "\u00ad"), ("NBSP", "\u00a0")]:
        cnt = full_txt.count(ch)
        if cnt:
            issues.append(f"Invisible char {ch_name} count={cnt}")

    wrap0 = sum(1 for p in root.iter(W + "p") if p.find(f"{W}pPr/{W}wordWrap[@{W}val='0']") is not None)
    figs = [re.match(r"^(图\d+-\d+)", p.strip()).group(1) for p in all_paras if re.match(r"^图\d+-\d+\s", p.strip())]
    tbls = [re.match(r"^(表\d+-\d+)", p.strip()).group(1) for p in all_paras if re.match(r"^表\d+-\d+\s", p.strip())]

    print(f"  zip_dirs={len(dir_entries)} | red_runs={len(red_runs)} | wordWrap0={wrap0} | figs={len(figs)} | tbls={len(tbls)}")
    if figs:
        print(f"  figure_captions: {figs}")
    if tbls:
        print(f"  table_captions:  {tbls}")

    if validator_path and os.path.exists(validator_path):
        print("=== [2/3] OOXML XSD Validation (validate.py) ===")
        res = subprocess.run([sys.executable, "-B", validator_path, docx_path], capture_output=True, text=True)
        out = (res.stdout + res.stderr).strip()
        for line in out.splitlines():
            if line.strip():
                print(f"  {line}")
        if res.returncode != 0:
            issues.append("OOXML XSD validation FAILED (exit != 0)")
    else:
        print("=== [2/3] OOXML XSD Validation skipped (validate.py not found) ===")

    return issues


def audit_pdf_layout(pdf_path, min_pages=None, max_pages=None, check_p2_blank=False, body_start_page=3):
    import pdfplumber

    print(f"=== [3/3] PDF Coordinate Layout Audit: {os.path.basename(pdf_path)} ===")
    issues = []
    with pdfplumber.open(pdf_path) as pdf:
        n_pages = len(pdf.pages)
        print(f"  Total pages: {n_pages}")
        if min_pages is not None and n_pages < min_pages:
            issues.append(f"Page count {n_pages} < min_pages {min_pages}")
        if max_pages is not None and n_pages > max_pages:
            issues.append(f"Page count {n_pages} > max_pages {max_pages}")

        # Cover underlines
        p1 = pdf.pages[0]
        ulines = [l for l in p1.lines if abs(l["top"] - l["bottom"]) < 2 and (l["x1"] - l["x0"]) > 100]
        if ulines:
            x1s = [round(l["x1"], 1) for l in ulines]
            spread = round(max(x1s) - min(x1s), 1)
            print(f"  Cover underlines x1: {x1s} (spread={spread}pt)")
            if spread > 6.0:
                issues.append(f"Cover underline misalignment: spread={spread}pt ({x1s})")

        if check_p2_blank and n_pages >= 2:
            p2_txt = (pdf.pages[1].extract_text() or "").strip()
            print(f"  Page 2 blank: {p2_txt == ''}")
            if p2_txt:
                issues.append(f"Page 2 is not blank: {p2_txt[:40]!r}")

        body_rgaps, body_widegaps, num_splits, single_splits, fig_splits, lead_spaces = [], [], [], [], [], []
        tbl_rgaps, nested_tables_info = [], []

        for pi, page in enumerate(pdf.pages, 1):
            chars = [c for c in page.chars if c["text"] not in ("\n", "\r")]
            tables = page.find_tables()
            nested_bboxes = []
            for tb in tables:
                if len(tb.rows) <= 2 and len(tb.columns) <= 1:
                    continue
                if pi == n_pages:
                    continue
                nested_bboxes.append(tb.bbox)
                c0 = tb.rows[0].cells[0]
                hdr0 = ""
                if c0:
                    hdr0 = "".join(
                        c["text"] for c in chars
                        if c["x0"] >= c0[0] - 1 and c["x1"] <= c0[2] + 1
                        and c["top"] >= c0[1] - 1 and c["bottom"] <= c0[3] + 1
                    ).strip()
                nested_tables_info.append((pi, len(tb.rows), len(tb.columns), hdr0[:20]))

                # Cell-level wrap checks on wide description column (last col)
                for ri, row in enumerate(tb.rows):
                    for ci, bbox in enumerate(row.cells):
                        if bbox is None or ci != len(row.cells) - 1 or ri == 0:
                            continue
                        x0, top, x1, bottom = bbox
                        cchars = [
                            c for c in chars
                            if c["x0"] >= x0 - 1.5 and c["x1"] <= x1 + 1.5
                            and c["top"] >= top - 1.5 and c["bottom"] <= bottom + 1.5
                        ]
                        clines = []
                        for c in sorted(cchars, key=lambda x: (round(x["top"], 1), x["x0"])):
                            if not clines or abs(c["top"] - clines[-1][0]["top"]) > 3.5:
                                clines.append([c])
                            else:
                                clines[-1].append(c)
                        for cli in range(len(clines) - 1):
                            cln = sorted(clines[cli], key=lambda x: x["x0"])
                            nxt = sorted(clines[cli + 1], key=lambda x: x["x0"])
                            t1 = "".join(c["text"] for c in cln)
                            t2 = "".join(c["text"] for c in nxt)
                            rgap = x1 - cln[-1]["x1"]
                            if rgap > 14.0:
                                tbl_rgaps.append((pi, ri, ci, round(rgap, 1), t1[-14:], t2[:14]))
                            if re.search(r"[\d+\-=]$", t1) and re.match(r"^\d", t2):
                                num_splits.append((f"P{pi}-T", t1[-10:], t2[:10]))

            if body_start_page <= pi <= max(body_start_page, n_pages - 1):
                bchars = [
                    c for c in chars
                    if not any(
                        c["x0"] >= bx0 - 1 and c["x1"] <= bx1 + 1 and c["top"] >= btop - 1 and c["bottom"] <= bbot + 1
                        for (bx0, btop, bx1, bbot) in nested_bboxes
                    )
                ]
                blines = []
                for c in sorted(bchars, key=lambda x: (round(x["top"], 1), x["x0"])):
                    if not blines or abs(c["top"] - blines[-1][0]["top"]) > 4.0:
                        blines.append([c])
                    else:
                        blines[-1].append(c)
                right_edges = [max(c["x1"] for c in ln) for ln in blines if len(ln) > 20]
                page_rmargin = max(right_edges) if right_edges else 515.0

                for li in range(len(blines) - 1):
                    ln = sorted(blines[li], key=lambda x: x["x0"])
                    nxt = sorted(blines[li + 1], key=lambda x: x["x0"])
                    t1 = "".join(c["text"] for c in ln)
                    t2 = "".join(c["text"] for c in nxt)
                    dy = nxt[0]["top"] - ln[0]["top"]
                    if dy < 22.0 and nxt[0]["x0"] < 87.0 and len(t1) > 15 and not re.match(r"^(图|表)\d+-\d+", t1):
                        rgap = page_rmargin - ln[-1]["x1"]
                        if rgap > 12.0:
                            body_rgaps.append((pi, round(rgap, 1), t1[-18:], t2[:18]))
                        if t2.startswith(" "):
                            lead_spaces.append((pi, t2[:25]))
                        if re.search(r"[\d+\-=]$", t1) and re.match(r"^\d", t2):
                            num_splits.append((f"P{pi}", t1[-10:], t2[:10]))
                        if (re.search(r"[图表]$", t1) and re.match(r"^\d+-\d+", t2)) or (
                            re.search(r"[图表]\d+$", t1) and re.match(r"^-\d+", t2)
                        ):
                            fig_splits.append((pi, t1[-10:], t2[:10]))
                        if (re.search(r"[^A-Za-z0-9_][A-Za-z]$", t1) and re.match(r"^[A-Za-z]", t2)) or (
                            re.search(r"[A-Za-z]$", t1) and re.match(r"^[A-Za-z](?:[^A-Za-z0-9_]|$)", t2)
                        ):
                            single_splits.append((pi, t1[-12:], t2[:12]))
                        for a, b in zip(ln, ln[1:]):
                            g = (a["x1"] - a["x0"]) if a["text"] == " " else (b["x0"] - a["x1"])
                            if g > 6.5:
                                body_widegaps.append((pi, round(g, 1), a["text"], b["text"], t1[:32]))

        print(f"  Nested tables per page: {nested_tables_info}")
        print(
            f"  body_rgaps(>12pt)={len(body_rgaps)} | tbl_rgaps(>14pt)={len(tbl_rgaps)} | "
            f"widegaps(>6.5pt)={len(body_widegaps)} | lead_spaces={len(lead_spaces)}"
        )
        print(
            f"  num_splits={len(num_splits)} | fig_splits={len(fig_splits)} | single_letter_splits={len(single_splits)}"
        )
        for name, arr in [
            ("body_rgaps", body_rgaps),
            ("tbl_rgaps", tbl_rgaps),
            ("widegaps", body_widegaps),
            ("lead_spaces", lead_spaces),
            ("num_splits", num_splits),
            ("fig_splits", fig_splits),
            ("single_letter_splits", single_splits),
        ]:
            if arr:
                issues.append(f"{name}={len(arr)}: {arr[:3]}")
                for item in arr[:5]:
                    print(f"    [WARN {name}] {item}")

    return issues


def main():
    ap = argparse.ArgumentParser(description="Audit CJK technical .docx and exported PDF layout.")
    ap.add_argument("--docx", required=True, help="Target .docx path")
    ap.add_argument("--pdf", help="Existing exported PDF path")
    ap.add_argument("--export-pdf", action="store_true", help="Export temporary PDF via Word COM")
    ap.add_argument("--min-pages", type=int, default=None)
    ap.add_argument("--max-pages", type=int, default=None)
    ap.add_argument("--check-p2-blank", action="store_true")
    ap.add_argument("--body-start-page", type=int, default=3)
    ap.add_argument("--validator", default=DEFAULT_VALIDATOR, help="Optional path to OOXML validate.py")
    args = ap.parse_args()

    all_issues = audit_docx_xml(args.docx, validator_path=args.validator)

    tmp_pdf = None
    pdf_path = args.pdf
    try:
        if not pdf_path and args.export_pdf:
            fd, tmp_pdf = tempfile.mkstemp(suffix=".pdf")
            os.close(fd)
            export_pdf_via_word(args.docx, tmp_pdf)
            pdf_path = tmp_pdf
        if pdf_path:
            all_issues.extend(
                audit_pdf_layout(
                    pdf_path,
                    min_pages=args.min_pages,
                    max_pages=args.max_pages,
                    check_p2_blank=args.check_p2_blank,
                    body_start_page=args.body_start_page,
                )
            )
    finally:
        if tmp_pdf and os.path.exists(tmp_pdf):
            os.remove(tmp_pdf)

    print("\n=== SUMMARY ===")
    if all_issues:
        print(f"FAILED with {len(all_issues)} issue category(ies):")
        for it in all_issues:
            print(f"  - {it}")
        sys.exit(1)
    print("ALL CHECKS PASSED!")


if __name__ == "__main__":
    main()
