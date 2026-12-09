#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""源文件全文实测提取。

支持 PDF / docx / xlsx，统一输出纯文本 dump，供第 1 步阅读与第 3 步判定使用。
docx 走 zipfile 直读 document.xml —— 部分客户 docx 的 rels 损坏，python-docx 会报错。

用法：
    python scripts/extract_base.py <文件> [-o out.txt] [--maxrow N]

示例：
    python scripts/extract_base.py base.pdf -o base_dump.txt
    python scripts/extract_base.py 客户自做版.docx -o docx_dump.txt
    python scripts/extract_base.py 参数表.xlsx -o param_dump.txt
"""
import argparse
import os
import sys
import zipfile
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _ptext(el):
    return "".join(t.text or "" for t in el.iter(W + "t"))


def extract_pdf(path):
    import pymupdf

    doc = pymupdf.open(path)
    out = [f"PAGES {doc.page_count}"]
    for i in range(doc.page_count):
        pg = doc[i]
        txt = pg.get_text().strip()
        out.append(f"\n########## PAGE {i + 1} "
                   f"({pg.rect.width:.0f}x{pg.rect.height:.0f}) chars={len(txt)} ##########")
        out.append(txt)
    doc.close()
    return "\n".join(out)


def extract_docx(path):
    """逐段逐表解析。rels 损坏的 docx 也能读。"""
    z = zipfile.ZipFile(path)
    xml = z.read("word/document.xml")
    z.close()
    body = ET.fromstring(xml).find(W + "body")
    if body is None:
        raise ValueError("document.xml 无 body 节点")

    out = []
    idx = 0
    for el in body:
        tag = el.tag.replace(W, "")
        if tag == "p":
            t = _ptext(el).strip()
            if t:
                out.append(f"[{idx}] P: {t}")
                idx += 1
        elif tag == "tbl":
            rows = []
            for tr in el.findall(W + "tr"):
                cells = [" ".join(_ptext(p).strip() for p in tc.findall(W + "p")).strip()
                         for tc in tr.findall(W + "tc")]
                rows.append(cells)
            out.append(f"[{idx}] TBL rows={len(rows)}")
            for r in rows:
                out.append("    | " + " | ".join(r))
            idx += 1
    out.insert(0, f"ITEMS {idx}")
    return "\n".join(out)


def extract_xlsx(path, maxrow=300):
    """只导出可见工作表；隐藏表标注但不导出内容。"""
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    out = [f"FILE: {path}"]
    for ws in wb.worksheets:
        state = ws.sheet_state
        out.append(f"\n=== SHEET: {ws.title} state={state} dims={ws.dimensions} ===")
        if state != "visible":
            out.append("  [隐藏表 —— 不采信，不导出内容]")
            continue
        for r in ws.iter_rows(min_row=1, max_row=min(ws.max_row, maxrow), values_only=True):
            vals = [("" if v is None else str(v).strip().replace("\n", "/")) for v in r]
            while vals and vals[-1] == "":
                vals.pop()
            if vals:
                out.append(" | ".join(vals))
    wb.close()
    return "\n".join(out)


def main():
    ap = argparse.ArgumentParser(description="源文件全文实测提取")
    ap.add_argument("path", help="PDF / docx / xlsx 路径")
    ap.add_argument("-o", "--out", help="输出文件；缺省打印到 stdout")
    ap.add_argument("--maxrow", type=int, default=300, help="xlsx 每表最大行数（默认 300）")
    args = ap.parse_args()

    if not os.path.exists(args.path):
        print(f"文件不存在: {args.path}", file=sys.stderr)
        return 2

    ext = os.path.splitext(args.path)[1].lower()
    try:
        if ext == ".pdf":
            text = extract_pdf(args.path)
        elif ext == ".docx":
            text = extract_docx(args.path)
        elif ext in (".xlsx", ".xlsm"):
            text = extract_xlsx(args.path, args.maxrow)
        else:
            print(f"不支持的扩展名: {ext}（支持 pdf/docx/xlsx/xlsm）", file=sys.stderr)
            return 2
    except Exception as e:  # noqa: BLE001
        print(f"提取失败: {type(e).__name__}: {e}", file=sys.stderr)
        return 1

    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
        print(f"WROTE {args.out}  {len(text)} chars")
    else:
        sys.stdout.write(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
