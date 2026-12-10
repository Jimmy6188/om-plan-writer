#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""docx 带页码提取（Word COM via win32com）。

问题：docx 本身不存页码，页码是 Word 渲染时算的。用 zipfile 读 document.xml
只能拿到段落序号（提取时的 [145]），用户在 Word 里看不到这个号，无法定位。

本脚本用 win32com 驱动本机 Word，逐段取所在页码（wdActiveEndPageNumber = 3），
输出 `[p3|§2.2] 文本` 格式的 dump，后续引用可给真实页码。

用法：
    python scripts/docx_pages.py <docx> [-o out.txt] [--no-word]

前置：本机安装 Microsoft Word + pywin32（pip install pywin32）。
Word 不可用时降级为 zipfile 提取（无页码），首行标 `PAGEMAP=unavailable`，
提示改用「章节标题 + 关键词」定位。

退出码：0 成功含页码；1 已降级无页码；2 文件不存在。
"""
import argparse
import os
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
WD_ACTIVE_END_PAGE = 3


def via_word(path):
    """返回 [(page, text)] 或 None（Word 不可用）。"""
    try:
        import win32com.client as win32
    except ImportError:
        return None

    word = None
    doc = None
    try:
        word = win32.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        # ReadOnly=True, AddToRecentFiles=False
        doc = word.Documents.Open(os.path.abspath(path), False, True, False)
        n = doc.Paragraphs.Count
        out = []
        for i in range(1, n + 1):
            p = doc.Paragraphs.Item(i)
            t = p.Range.Text
            if t is None:
                continue
            t = re.sub(r"[\r\n\a\t\x07]", " ", t).strip()
            if not t:
                continue
            try:
                pg = int(p.Range.Information(WD_ACTIVE_END_PAGE))
            except Exception:  # noqa: BLE001
                pg = 0
            out.append((pg, t))
        return out
    except Exception:  # noqa: BLE001
        return None
    finally:
        if doc is not None:
            try:
                doc.Close(0)
            except Exception:  # noqa: BLE001
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:  # noqa: BLE001
                pass


def fallback(path):
    """Word 不可用时的降级：zipfile 提取，无页码。"""
    z = zipfile.ZipFile(path)
    xml = z.read("word/document.xml")
    z.close()
    body = ET.fromstring(xml).find(W + "body")
    out = ["PAGEMAP=unavailable  # Word 不可用，无法取页码；引用请改用「章节标题 + 关键词」定位"]
    idx = 0
    for el in body:
        tag = el.tag.replace(W, "")
        if tag == "p":
            t = "".join(x.text or "" for x in el.iter(W + "t")).strip()
            if t:
                out.append(f"[p?|#{idx}] {t}")
                idx += 1
        elif tag == "tbl":
            rows = []
            for tr in el.findall(W + "tr"):
                cells = [" ".join("".join(x.text or "" for x in p.iter(W + "t")).strip()
                                  for p in tc.findall(W + "p")).strip()
                         for tc in tr.findall(W + "tc")]
                rows.append(cells)
            out.append(f"[p?|#{idx}] TBL rows={len(rows)}")
            for r in rows:
                out.append("    | " + " | ".join(r))
            idx += 1
    return "\n".join(out), idx


def main():
    ap = argparse.ArgumentParser(description="docx 带页码提取（Word COM）")
    ap.add_argument("path", help="docx 路径")
    ap.add_argument("-o", "--out", help="输出文件；缺省打印到 stdout")
    ap.add_argument("--no-word", action="store_true", help="强制降级，不用 Word")
    args = ap.parse_args()

    if not os.path.exists(args.path):
        print(f"文件不存在: {args.path}", file=sys.stderr)
        return 2

    pairs = None if args.no_word else via_word(args.path)

    if pairs:
        n = len(pairs)
        pages = max(p for p, _ in pairs) if pairs else 0
        lines = [f"PAGES={pages}"]
        for i, (pg, t) in enumerate(pairs, 1):
            lines.append(f"[p{pg}|#{i}] {t}")
        text = "\n".join(lines)
        degraded = False
    else:
        text, n = fallback(args.path)
        degraded = True

    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
        print(f"WROTE {args.out}  {len(text)} chars  {n} 单元"
              + ("  [已降级：无页码]" if degraded else f"  [含页码，共 {pages} 页]"))
    else:
        sys.stdout.write(text)

    return 1 if degraded else 0


if __name__ == "__main__":
    sys.exit(main())
