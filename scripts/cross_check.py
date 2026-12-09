#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""模板 × 骨架交叉检查（第 4 步）。

拿通用目录模板逐条对骨架 dump 做覆盖检查，输出三态：模板有骨架无 / 骨架有模板无 / 弱覆盖。
可选标记（"（可选）""（根据实车配置）"）单列，不计入缺失 —— 由人工按 EBOM 消解后再判。

用法：
    python scripts/cross_check.py --template <模板.xlsx> --skeleton <骨架dump.txt> [-o out.txt]

模板 xlsx 需含「内容结构」列（电车/油车通用模板均满足）。骨架 dump 用 extract_base.py 生成。
"""
import argparse
import os
import re
import sys

OPT_MARKERS = ("（可选）", "(可选)", "（根据实车配置）", "(根据实车配置)",
               "（根据实际配置说明）", "(根据实际配置说明)", "可选说明")

# 同义词归一：模板与骨架用词不同但指同一内容时不算缺失。
# 只放「确定等价」的词对；不确定的不要加，宁可报缺失让人工判。
SYNONYMS = [
    ("警示符号", "警告符号"),
    ("车辆信息", "车身信息"),
    ("主要部件", "车体部品"),
    ("主要部件", "车身部件"),
    ("鞍座", "座垫"),
    ("调速手把", "转把"),
    ("如何充电", "充电方法"),
    ("安全指南", "安全须知"),
    ("安全指南", "安全注意事项"),
    ("智能手机APP", "APP"),
    ("智能手机APP", "APP绑定"),
    ("电池的安装与拆卸", "电池取出"),
    ("电池的安装与拆卸", "电池拆装"),
    ("制动片和制动盘", "碟刹片"),
    ("制动片和制动盘", "制动盘检查"),
    ("常见故障排除办法", "车辆故障及解决办法"),
    ("常见故障排除办法", "故障及解决办法"),
    ("技术参数表", "技术参数"),
    ("骑行前的检查", "骑行前车辆检查项"),
    ("骑行前的检查", "驾驶前的准备及检查"),
    ("方向把锁", "龙头锁"),
    ("侧边撑断电开关", "边撑"),
    ("电气原理图", "电路图"),
    ("手把开关", "左手把开关"),
    ("手把开关", "右手把开关"),
    ("侧支架", "边撑"),
    ("侧支架", "侧边撑"),
]


def expand(key):
    """把一个归一化 key 扩展成同义词集合（含自身）。"""
    out = {key}
    for a, b in SYNONYMS:
        na, nb = norm(a), norm(b)
        if key == na:
            out.add(nb)
        elif key == nb:
            out.add(na)
    return out


def read_template(path):
    """读模板 xlsx 的「内容结构」列。

    返回 [(行号, 文本, 是否可选, 类别)]，类别取：
      entry  节级条目，参与交叉检查
      chapter 章级标题，只列出不判缺失（章名不同是正常的）
      front  前置/后置页（封面/前言/封底），不参与判定
      note   备注行（以 - 开头或无编号的说明），不参与判定
    """
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    entries = []
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        for i, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row,
                                             max_col=2, values_only=True), 1):
            cell = row[0]
            if cell is None:
                continue
            text = str(cell).strip()
            if not text or text in ("内容结构", "备注"):
                continue
            note = str(row[1]).strip() if len(row) > 1 and row[1] else ""
            is_opt = any(m in text or m in note for m in OPT_MARKERS)
            entries.append((f"{ws.title}#r{i}", text, is_opt, classify(text)))
    wb.close()
    return entries


def classify(text):
    """判条目类别。章级/前置页/备注行不参与缺失判定。"""
    if text in ("封面", "封底", "前言", "目录", "致顾客", "引言"):
        return "front"
    if text.startswith("-") or text.startswith("—"):
        return "note"
    # 顶层章号：形如 "1." "10." 且后面不带二级编号
    if re.match(r"^\d+[\.．]\s*\S", text) and not re.match(r"^\d+[\.．]\d", text):
        return "chapter"
    # 占位编号 "3.X" 视为节级条目
    return "entry"


def norm(s):
    """归一化：去编号前缀、去空白与标点，便于子串命中。"""
    s = re.sub(r"^[\d\.Xx]+[\.\s、]*", "", s)
    s = re.sub(r"[\s　（）()【】\[\]、，,。·\-—/]+", "", s)
    return s.lower()


def check(entries, skeleton):
    """返回 (缺失, 弱覆盖, 可选待消解, 已覆盖, 章级, 其他)。

    只有 entry 类别参与缺失/弱覆盖判定；chapter / front / note 只列出供人工参考。
    """
    sk = norm(skeleton)
    missing, weak, optional, covered = [], [], [], []
    chapters, others = [], []
    for loc, text, is_opt, kind in entries:
        if kind == "chapter":
            chapters.append((loc, text))
            continue
        if kind in ("front", "note"):
            others.append((loc, text, kind))
            continue
        key = norm(text)
        if not key:
            continue
        variants = expand(key)
        hit_key = next((v for v in variants if v in sk), None)
        if hit_key:
            covered.append((loc, text, key if hit_key == key else hit_key))
            continue
        # 弱覆盖：关键词（含同义词）只出现少量次，或只在表格/免责语境出现
        core = re.sub(r"(检查|更换|调节|说明|使用|方法|及|与|和|的|等)+$", "", key)
        hit = max((sk.count(c) for c in expand(core) if c), default=0)
        if is_opt:
            optional.append((loc, text, hit))
        elif hit >= 1:
            weak.append((loc, text, hit))
        else:
            missing.append((loc, text))
    return missing, weak, optional, covered, chapters, others


def main():
    ap = argparse.ArgumentParser(description="模板 × 骨架交叉检查")
    ap.add_argument("--template", required=True, help="通用目录模板 xlsx")
    ap.add_argument("--skeleton", required=True, help="骨架 dump（extract_base.py 输出）")
    ap.add_argument("-o", "--out", help="输出文件；缺省打印")
    args = ap.parse_args()

    for p in (args.template, args.skeleton):
        if not os.path.exists(p):
            print(f"文件不存在: {p}", file=sys.stderr)
            return 2

    entries = read_template(args.template)
    with open(args.skeleton, encoding="utf-8") as f:
        skeleton = f.read()

    missing, weak, optional, covered, chapters, others = check(entries, skeleton)
    n_entry = len(entries) - len(chapters) - len(others)

    lines = []
    lines.append("== 模板 × 骨架交叉检查 ==")
    lines.append(f"模板: {args.template}  条目 {len(entries)}"
                 f"（节级 {n_entry} / 章级 {len(chapters)} / 前置与备注 {len(others)}）")
    lines.append(f"骨架: {args.skeleton}  {len(skeleton)} chars")
    lines.append(f"节级判定：已覆盖 {len(covered)} / 弱覆盖 {len(weak)} / "
                 f"缺失 {len(missing)} / 可选待消解 {len(optional)}\n")
    lines.append("说明：章级标题与前置页不判缺失 —— 骨架章名与模板不同是正常的，"
                 "只在文末列出供人工比对章节组织方式。\n")

    lines.append(f"--- 模板有、骨架无（{len(missing)} 项）---")
    lines.append("逐条判：新增 / 不适用判删并说明理由")
    for loc, text in missing:
        lines.append(f"  [{loc}] {text}")

    lines.append(f"\n--- 弱覆盖（{len(weak)} 项）---")
    lines.append("关键词出现但无独立小节；判：补独立小节 / 明确并入哪一节")
    for loc, text, hit in weak:
        lines.append(f"  [{loc}] {text}  (命中 {hit} 次)")

    lines.append(f"\n--- 可选标记待消解（{len(optional)} 项）---")
    lines.append("先按 EBOM/配置表判新车是否具备，不具备直接判删，不得报成骨架缺")
    for loc, text, hit in optional:
        lines.append(f"  [{loc}] {text}  (命中 {hit} 次)")

    lines.append(f"\n--- 已覆盖（{len(covered)} 项）---")
    for loc, text, via in covered:
        note = "" if via == norm(text) else f"  (经同义词命中: {via})"
        lines.append(f"  [{loc}] {text}{note}")

    lines.append(f"\n--- 章级标题对照（{len(chapters)} 项，不判缺失）---")
    lines.append("模板章 vs 骨架章的章节组织差异，由人工判断是否需要调整骨架")
    for loc, text in chapters:
        lines.append(f"  [{loc}] {text}")

    lines.append(f"\n--- 前置页与备注行（{len(others)} 项，不参与判定）---")
    for loc, text, kind in others:
        lines.append(f"  [{loc}] {text}  ({kind})")

    out = "\n".join(lines)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(out)
        print(f"WROTE {args.out}")
        print(f"节级：已覆盖 {len(covered)} / 弱覆盖 {len(weak)} / 缺失 {len(missing)} "
              f"/ 可选待消解 {len(optional)}")
        print(f"章级 {len(chapters)} / 前置与备注 {len(others)}（不判缺失）")
    else:
        print(out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
