#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""data.json → HTML 建议报告 + xlsx 目录大纲（同源）。

两份产物出自同一份数据，不会互相不一致。版式按 references/report-template.md v1。

用法：
    python scripts/build.py data.json -o <输出目录>
    python scripts/build.py data.json -o out --only html
    python scripts/build.py data.json -o out --only xlsx
"""
import argparse
import html
import json
import os
import sys

# 处置 → 配色类
ACT_CLASS = {
    "留用": "ok", "留用+改写": "ok",
    "改写": "warn", "改写+新增": "warn",
    "重做": "bad", "大量改写": "bad", "大量删除+重写": "bad", "整章重写": "bad",
    "删除": "del", "整章删除": "del",
    "暂缓": "hold", "暂缓定稿": "hold",
    "重排": "mut",
}
LV_CLASS = {"P0": "bad", "P1": "warn", "P2": "info"}
SUP_CLASS = {"可直接补入": "ok", "需改写后补入": "warn", "不适用": "mut"}
BASIS_CLASS = {"有据": "ok", "需确认": "warn", "—": "mut"}

CSS = """
:root{--bg:#f6f7f4;--card:#fff;--line:#e3e4df;--ink:#1f241f;--muted:#6b716b;
--accent:#0f6e5c;--accent-bg:#e1f5ee;--ok:#2f6b1d;--ok-bg:#eaf3de;
--warn:#b25b12;--warn-bg:#faeeda;--bad:#a32d2d;--bad-bg:#fcebeb;
--info:#185fa5;--info-bg:#e6f1fb;--purple:#534ab7;--purple-bg:#eeedfe;
--mut:#5f5e5a;--mut-bg:#f1efe8}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);
font-family:"Segoe UI","Microsoft YaHei",system-ui,sans-serif;font-size:13.5px;line-height:1.6}
.wrap{max-width:1440px;margin:0 auto;padding:26px 20px 70px}
h1{font-size:22px;margin:4px 0 6px;font-weight:500}
h2{font-size:17px;margin:36px 0 8px;font-weight:500;color:var(--accent);
border-bottom:2px solid var(--accent);padding-bottom:6px;display:flex;align-items:baseline;gap:10px}
h2 .cnt{font-size:12px;color:var(--muted);font-weight:400}
h3{font-size:14.5px;margin:18px 0 8px;font-weight:500}
p{margin:6px 0}.meta{color:var(--muted);font-size:12.5px;margin-bottom:10px}
.lead{color:var(--muted);font-size:13px;margin:4px 0 12px}
.stats{display:flex;gap:12px;margin:14px 0 8px;flex-wrap:wrap}
.stat{flex:1;min-width:140px;background:var(--card);border:1px solid var(--line);
border-radius:10px;padding:12px 14px}
.stat .n{font-size:26px;font-weight:500;line-height:1.2}
.stat .l{font-size:12px;color:var(--muted);margin-top:2px}
.s-a .n{color:var(--ok)}.s-b .n{color:var(--warn)}.s-c .n{color:var(--bad)}
.s-d .n{color:var(--info)}.s-e .n{color:var(--purple)}.s-f .n{color:var(--mut)}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px;margin:10px 0}
.card.alert{border-left:4px solid var(--bad);background:#fffafa}
.card.note{border-left:4px solid var(--info);background:#fafcff}
.card.good{border-left:4px solid var(--ok);background:#fafdf7}
table{width:100%;border-collapse:collapse;font-size:12.5px}
th{background:var(--accent-bg);text-align:left;padding:7px 8px;border:1px solid var(--line);font-weight:500}
td{padding:6px 8px;border:1px solid var(--line);vertical-align:top}
tbody tr:nth-child(even) td{background:#fafbf9}
tbody tr:hover td{background:#f0f7f4}
.tblwrap{overflow-x:auto;border-radius:8px}
td.no{font-family:Consolas,monospace;font-size:11.5px;color:var(--info);white-space:nowrap}
td.item{font-weight:500}
td.src{font-size:11.5px;color:var(--muted)}
td.blk{font-size:11.5px;color:var(--bad)}
td.ban{font-size:11.5px;color:var(--bad);background:#fff8f8}
.p{color:var(--muted);font-size:11.5px}
.badge{display:inline-block;padding:1px 8px;border-radius:10px;font-size:11.5px;white-space:nowrap}
.b-ok{background:var(--ok-bg);color:var(--ok)}.b-warn{background:var(--warn-bg);color:var(--warn)}
.b-bad{background:var(--bad-bg);color:var(--bad)}.b-info{background:var(--info-bg);color:var(--info)}
.b-pur{background:var(--purple-bg);color:var(--purple)}.b-mut{background:var(--mut-bg);color:var(--mut)}
.b-del{background:#f1efe8;color:#a32d2d;text-decoration:line-through}
.b-hold{background:var(--purple-bg);color:var(--purple)}
ul,ol{margin:6px 0;padding-left:22px}li{margin:3px 0}
.toolbar{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin:14px 0 4px;
position:sticky;top:0;background:var(--bg);padding:8px 0;z-index:5;border-bottom:1px solid var(--line)}
.btn{padding:5px 12px;border:1px solid var(--line);border-radius:16px;background:var(--card);
color:var(--ink);font:inherit;font-size:12.5px;cursor:pointer}
.btn:hover{border-color:var(--accent);color:var(--accent)}
.btn.on{background:var(--accent);border-color:var(--accent);color:#fff}
#q{flex:1;min-width:220px;padding:6px 10px;border:1px solid var(--line);border-radius:16px;
font:inherit;font-size:12.5px;background:var(--card)}
#q:focus{outline:none;border-color:var(--accent)}
nav.toc{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:12px 18px;margin:14px 0}
nav.toc ol{columns:2;column-gap:34px;margin:0;padding-left:20px;font-size:13px}
nav.toc a{color:var(--ink);text-decoration:none}nav.toc a:hover{color:var(--accent)}
.hide{display:none!important}
code{background:#f1efe8;padding:1px 5px;border-radius:4px;font-size:12px}
.kv{display:grid;grid-template-columns:130px 1fr;gap:4px 12px;font-size:12.5px}
.kv b{color:var(--muted);font-weight:500}
.flow{display:flex;gap:8px;align-items:stretch;flex-wrap:wrap;margin:10px 0}
.step{flex:1;min-width:150px;background:var(--card);border:1px solid var(--line);border-radius:8px;padding:10px 12px}
.step .t{font-size:12px;color:var(--accent);font-weight:600;margin-bottom:3px}
.step .d{font-size:12px;color:var(--muted)}
.step .o{font-size:11.5px;color:var(--bad);margin-top:4px}
.selfcheck td:first-child{width:130px;font-weight:500}
.selfcheck .ok{color:var(--ok)}.selfcheck .no{color:var(--bad)}.selfcheck .q{color:var(--warn)}
table.agg td{vertical-align:top}
table.agg tr.chsep td{background:var(--accent-bg);color:var(--accent);font-weight:600;
font-size:12.5px;padding:5px 8px;letter-spacing:.5px}
table.agg tr.sub td{background:#fbfdf9;border-left:3px solid var(--ok)}
table.agg tr.sub td.no{color:var(--ok);font-size:11px}
table.agg tr.newrow td{background:#f7fbff;border-left:3px solid var(--info)}
table.agg tr.newrow td.no{color:var(--info);font-size:11px}
@media print{.toolbar{display:none!important}}
"""

JS = """
(function(){
 var btns=[].slice.call(document.querySelectorAll('.toolbar .btn'));
 var secs=[].slice.call(document.querySelectorAll('section'));
 var q=document.getElementById('q'),hit=document.getElementById('hit');
 var cur='ALL';
 function apply(){
  var kw=(q.value||'').trim().toLowerCase(),shown=0;
  secs.forEach(function(s){
   var rows=s.querySelectorAll('tbody tr'),vis=0;
   rows.forEach(function(r){
    var txt=r.textContent.toLowerCase();
    var b=r.querySelector('.badge');
    var actOk=(cur==='ALL')||(b&&b.textContent.indexOf(cur)>-1);
    var ok=actOk&&(!kw||txt.indexOf(kw)>-1);
    r.classList.toggle('hide',!ok);
    if(ok)vis++;
   });
   var fixed=(s.dataset.fixed==='1');
   if(fixed){s.classList.toggle('hide',(cur!=='ALL'||kw!==''));}
   else{s.classList.toggle('hide',vis===0);}
   shown+=vis;
  });
  hit.textContent=(kw||cur!=='ALL')?('匹配 '+shown+' 行'):'';
  if(cur!=='ALL'||kw){
   var first=document.querySelector('section:not(.hide)');
   if(first)first.scrollIntoView({block:'start'});
  }
 }
 btns.forEach(function(b){b.addEventListener('click',function(){
  cur=b.dataset.f;
  btns.forEach(function(x){x.classList.toggle('on',x===b);});
  apply();
 });});
 q.addEventListener('input',apply);
})();
"""


def esc(s):
    return html.escape(str(s), quote=False)


def act_badge(act):
    return f'<span class="badge b-{ACT_CLASS.get(act, "mut")}">{esc(act)}</span>'


def lv_badge(lv):
    return f'<span class="badge b-{LV_CLASS.get(lv, "mut")}">{esc(lv)}</span>'


def sup_badge(verdict):
    return f'<span class="badge b-{SUP_CLASS.get(verdict, "mut")}">{esc(verdict)}</span>'


def basis_badge(basis):
    return f'<span class="badge b-{BASIS_CLASS.get(basis, "mut")}">{esc(basis)}</span>'


def build_html(d, outpath):
    m = d["meta"]
    ch = d.get("chapters", [])
    sec = d.get("sections", [])
    new = d.get("newSections", [])
    blk = d.get("blockers", [])
    src = d.get("sources", [])
    pic = d.get("pictures", [])
    batch = d.get("batches", [])
    concl = d.get("conclusions", [])
    sup = d.get("supplements", [])
    terms = d.get("terms", [])
    xcheck = d.get("crossCheck", [])
    fixes = d.get("ledgerFixes", [])
    selfc = d.get("selfCheck", [])

    # 统计
    def cnt(pred, items=sec, key="act"):
        return len([x for x in items if pred(x.get(key, ""))])

    n_keep = cnt(lambda a: a.startswith("留用"))
    n_mod = cnt(lambda a: a.startswith("改写"))
    n_redo = cnt(lambda a: a in ("重做", "大量改写", "大量删除+重写", "整章重写"))
    n_del = cnt(lambda a: "删除" in a)
    n_hold = cnt(lambda a: a.startswith("暂缓"))
    n_p0 = len([b for b in blk if b.get("level") == "P0"])
    n_p1 = len([b for b in blk if b.get("level") == "P1"])
    n_p2 = len([b for b in blk if b.get("level") == "P2"])
    n_sup_direct = len([s for s in sup if s.get("verdict") == "可直接补入"])
    n_sup_mod = len([s for s in sup if s.get("verdict") == "需改写后补入"])
    n_sup_na = len([s for s in sup if s.get("verdict") == "不适用"])
    n_basis_ok = len([s for s in sup if s.get("basis") == "有据"])
    n_basis_need = len([s for s in sup if s.get("basis") == "需确认"])

    h = [f'<!DOCTYPE html><html lang="zh-CN"><head><meta charset="UTF-8">',
         '<meta name="viewport" content="width=device-width,initial-scale=1">',
         f'<title>{esc(m["title"])}</title><style>{CSS}</style></head><body><div class="wrap">']

    h.append(f'<h1>{esc(m["title"])}</h1>')
    h.append(f'<div class="meta">{esc(m.get("date", ""))} · 项目 {esc(m.get("project", ""))}'
             f' · {esc(m.get("scope", ""))}</div>')

    # 头部信息块
    h.append('<div class="card note"><div class="kv">')
    h.append(f'<b>骨架模式</b><span>{esc(m["skeletonMode"])}</span>')
    h.append(f'<b>骨架来源</b><span>{esc(m["skeletonSource"])}</span>')
    if m.get("manualRole"):
        h.append(f'<b>手册定位</b><span>{esc(m["manualRole"])}</span>')
    for s in src:
        if s.get("isSkeleton"):
            continue
        h.append(f'<b>{esc(s["name"])}</b><span>{esc(s["path"])}'
                 f'<br><span class="p">{esc(s.get("scale", ""))} · 角色：{esc(s.get("role", ""))}</span></span>')
    h.append(f'<b>数值基准</b><span>{esc(m.get("valuePriority", ""))}</span>')
    if m.get("template"):
        h.append(f'<b>通用模板</b><span>{esc(m["template"])}</span>')
    h.append('</div></div>')

    # 统计
    h.append('<div class="stats">')
    for cls, n, lbl in [("s-a", n_keep, "节 · 留用"), ("s-b", n_mod, "节 · 改写"),
                        ("s-c", n_redo, "节 · 重做"), ("s-f", n_del, "节 · 删除"),
                        ("s-e", n_hold, "节 · 暂缓"), ("s-d", len(new), "项 · 新增"),
                        ("s-a", n_sup_direct, "补充 · 可直接补入"),
                        ("s-b", n_sup_mod, "补充 · 需改写"),
                        ("s-f", n_sup_na, "补充 · 不适用"),
                        ("s-a", n_basis_ok, "补充 · 有据"),
                        ("s-c", n_basis_need, "补充 · 待确认/裁决"),
                        ("s-c", n_p0, "P0 阻断项")]:
        h.append(f'<div class="stat {cls}"><div class="n">{n}</div><div class="l">{lbl}</div></div>')
    h.append('</div>')

    # 核心结论
    if concl:
        h.append('<div class="card alert"><h3 style="margin-top:0">核心结论</h3><ol>')
        for c in concl:
            h.append(f'<li>{esc(c)}</li>')
        h.append('</ol></div>')

    # 目录
    h.append('<nav class="toc"><ol>')
    toc = [("s1", "1 三源角色定位与引用规则"), ("s2", "2 章级处置建议"),
           ("s3", "3 节级处置明细（含补充项与新增）")]
    if terms:
        toc.append(("s4", "4 建议术语"))
    toc += [("s5", "5 阻断项与优先级"), ("s6", "6 模板交叉检查"),
            ("s7", "7 配图方案"), ("s8", "8 撰写批次排序"),
            ("s9", "9 验收自评")]
    if fixes:
        toc.append(("s10", "10 台账需更正事项"))
    for i, t in toc:
        h.append(f'<li><a href="#{i}">{t}</a></li>')
    h.append('</ol></nav>')

    # 工具条
    h.append('<div class="toolbar">')
    for f, lbl in [("ALL", "全部"), ("留用", "留用"), ("改写", "改写"),
                   ("重做", "重做"), ("删除", "删除"), ("暂缓", "暂缓")]:
        on = ' class="btn on"' if f == "ALL" else ' class="btn"'
        h.append(f'<button{on} data-f="{f}">{lbl}</button>')
    h.append('<input id="q" type="search" placeholder="搜索章节、部件、来源、C 编号…">')
    h.append('<span id="hit" class="p"></span></div>')

    # s1 三源
    h.append('<section id="s1" data-fixed="1"><h2>1 三源角色定位与引用规则'
             f'<span class="cnt">{len(src)} 个来源</span></h2>')
    h.append('<div class="tblwrap"><table><thead><tr><th style="width:110px">来源</th>'
             '<th style="width:240px">文件 / 规模</th><th style="width:130px">角色</th>'
             '<th style="width:32%">可引用</th><th style="width:26%">禁止引用</th></tr></thead><tbody>')
    for s in src:
        h.append(f'<tr><td class="item">{esc(s["name"])}</td>'
                 f'<td class="src">{esc(s["path"])}<br><span class="p">{esc(s.get("scale", ""))}</span></td>'
                 f'<td><span class="badge b-info">{esc(s.get("role", ""))}</span></td>'
                 f'<td>{esc(s.get("use", ""))}</td>'
                 f'<td class="ban">{esc(s.get("ban", ""))}</td></tr>')
    h.append('</tbody></table></div>')
    if m.get("citationRules"):
        h.append('<div class="card good"><h3 style="margin-top:0">引用规则</h3><ol>')
        for r in m["citationRules"]:
            h.append(f'<li>{esc(r)}</li>')
        h.append('</ol></div>')
    h.append('</section>')

    # s2 章级
    h.append(f'<section id="s2"><h2>2 章级处置建议<span class="cnt">{len(ch)} 章</span></h2>')
    h.append('<div class="tblwrap"><table><thead><tr><th style="width:42px">章</th>'
             '<th style="width:150px">章名</th><th style="width:110px">处置</th>'
             '<th>理由与要点</th><th style="width:250px">引用来源</th>'
             '<th style="width:130px">阻断项</th></tr></thead><tbody>')
    for c in ch:
        h.append(f'<tr><td class="no">{esc(c["no"])}</td><td class="item">{esc(c["name"])}</td>'
                 f'<td>{act_badge(c["act"])}</td><td>{esc(c["why"])}</td>'
                 f'<td class="src">{esc(c.get("src", ""))}</td>'
                 f'<td class="blk">{esc(c.get("block", "—"))}</td></tr>')
    h.append('</tbody></table></div></section>')

    # s3 节级（聚合视图：每节下紧跟该节的补充项，每章末尾跟该章的新增章节）
    sup_by_target = {}
    for x in sup:
        sup_by_target.setdefault(x["target"], []).append(x)
    new_by_ch = {}
    for n in new:
        if n.get("chapter"):
            new_by_ch.setdefault(str(n["chapter"]), []).append(n)

    h.append(f'<section id="s3"><h2>3 节级处置明细（含补充项与新增）'
             f'<span class="cnt">{len(sec)} 节 · 补充 {len(sup)} · 新增 {len(new)}</span></h2>')
    h.append(f'<p class="lead">留用 {n_keep}、改写 {n_mod}、重做 {n_redo}、删除 {n_del}、暂缓 {n_hold}。'
             '每节下方紧跟该节的参考源补充项（浅底缩进行），每章末尾跟该章的新增章节——'
             '一次看完一章的全部改动，不用上下翻。</p>')
    h.append('<div class="tblwrap"><table class="agg"><thead><tr>'
             '<th style="width:62px">节</th><th style="width:170px">标题 / 内容</th>'
             '<th style="width:100px">处置 / 判定</th>'
             '<th style="width:80px">依据</th><th>要点 / 补充内容</th>'
             '<th style="width:250px">引用来源 / 定位</th>'
             '<th style="width:80px">阻断</th></tr></thead><tbody>')

    cur_ch = None
    for s in sec:
        ch_no = str(s["no"]).split(".")[0]
        # 章分隔行
        if ch_no != cur_ch:
            cur_ch = ch_no
            cn = next((c["name"] for c in ch if str(c["no"]) == ch_no), "")
            h.append(f'<tr class="chsep"><td colspan="7">第 {esc(ch_no)} 章　{esc(cn)}</td></tr>')
        # 节行
        h.append(f'<tr><td class="no">{esc(s["no"])}</td>'
                 f'<td class="item">{esc(s["title"])}</td>'
                 f'<td>{act_badge(s["act"])}</td><td class="p">—</td>'
                 f'<td>{esc(s["point"])}</td>'
                 f'<td class="src">{esc(s.get("src", ""))}</td>'
                 f'<td class="blk">{esc(s.get("block", "—"))}</td></tr>')
        # 该节的补充项
        for x in sup_by_target.get(s["no"], []):
            h.append(f'<tr class="sub"><td class="no">└ 补</td>'
                     f'<td class="item">{esc(x["source"])}</td>'
                     f'<td>{sup_badge(x["verdict"])}</td>'
                     f'<td>{basis_badge(x.get("basis", "—"))}</td>'
                     f'<td>{esc(x["content"])}'
                     + (f'<br><span class="p">↳ {esc(x["point"])}</span>' if x.get("point") else "")
                     + f'</td>'
                     f'<td class="src">{esc(x.get("loc", ""))}</td>'
                     f'<td class="blk">{esc(x.get("block", "—"))}</td></tr>')
        # 章末尾：该章的新增章节（在该章最后一节后插入）
        is_last_of_ch = (sec.index(s) == len(sec) - 1
                         or str(sec[sec.index(s) + 1]["no"]).split(".")[0] != ch_no)
        if is_last_of_ch:
            for n in new_by_ch.get(ch_no, []):
                h.append(f'<tr class="newrow"><td class="no">＋ 新</td>'
                         f'<td class="item">{esc(n["pos"])}<br>{esc(n["name"])}</td>'
                         f'<td><span class="badge b-info">新增</span></td>'
                         f'<td class="p">—</td>'
                         f'<td>{esc(n["point"])}</td>'
                         f'<td class="src">{esc(n.get("src", ""))}</td>'
                         f'<td class="blk">{esc(n.get("block", "—"))}</td></tr>')
    h.append('</tbody></table></div></section>')

    # s4 建议术语（术语基准表）
    if terms:
        n_fixed = len([t for t in terms if t.get("status") == "已定"])
        n_pending = len([t for t in terms if t.get("status") == "待确认"])
        h.append(f'<section id="s4"><h2>4 建议术语<span class="cnt">'
                 f'已定 {n_fixed} · 待确认 {n_pending}</span></h2>')
        h.append('<div class="card note"><p style="margin:0 0 8px"><b>这是建议基准，不是强制锁定。</b>'
                 '目的是全篇统一，不是照抄客户用词——客户稿件也可能不规范、前后不一致。</p>'
                 '<p style="margin:0"><b>判定四维：</b>① 正确性（跨源一致性作代理判据）'
                 '② 统一度（同源主用词占比）③ 样本量（≥3 次才算有效，低于 3 次只进备注）'
                 '④ 客户习惯（仅备注，不作决定）。<br>'
                 '<b>校对时：</b>本表作变体扫描的<b>补充</b>依据，不作唯一标准；'
                 '逐段通读仍须进行，两者交叉验证。</p></div>')
        h.append('<div class="tblwrap"><table><thead><tr>'
                 '<th style="width:100px">建议用词</th><th style="width:130px">禁用 / 易混</th>'
                 '<th style="width:96px">状态</th><th>各源用词（次数 / 统一度）</th>'
                 '<th style="width:120px">依据</th><th style="width:210px">备注 / 待确认什么</th>'
                 '</tr></thead><tbody>')
        for t in terms:
            st = t.get("status", "已定")
            cls = "ok" if st == "已定" else "warn"
            h.append(f'<tr><td class="item">{esc(t["suggest"])}</td>'
                     f'<td class="src">{esc(t.get("banned", "—"))}</td>'
                     f'<td><span class="badge b-{cls}">{esc(st)}</span></td>'
                     f'<td class="src">{esc(t.get("evidence", ""))}</td>'
                     f'<td>{esc(t.get("basis", "—"))}</td>'
                     f'<td>{esc(t.get("note", ""))}</td></tr>')
        h.append('</tbody></table></div></section>')
    else:
        n_fixed = n_pending = 0

    # s5 阻断（补充项与新增已在 s3 聚合，不再单列）
    h.append(f'<section id="s5"><h2>5 阻断项与优先级<span class="cnt">'
             f'P0 {n_p0} · P1 {n_p1} · P2 {n_p2}</span></h2>')
    h.append('<p class="lead">P0 = 不答复无法动笔或写出来必错；P1 = 可先搭结构、数值待定；'
             'P2 = 可按现有最优值先写并标待确认。</p>')
    h.append('<div class="tblwrap"><table><thead><tr><th style="width:52px">级别</th>'
             '<th style="width:86px">编号</th><th style="width:170px">事项</th>'
             '<th>影响说明</th><th style="width:120px">涉及章节</th>'
             '<th style="width:200px">需客户答复</th></tr></thead><tbody>')
    for b in blk:
        h.append(f'<tr><td>{lv_badge(b["level"])}</td><td class="no">{esc(b["id"])}</td>'
                 f'<td class="item">{esc(b["item"])}</td><td>{esc(b["impact"])}</td>'
                 f'<td class="src">{esc(b.get("scope", ""))}</td>'
                 f'<td class="src">{esc(b.get("ask", ""))}</td></tr>')
    h.append('</tbody></table></div></section>')

    # s6 交叉检查
    h.append(f'<section id="s6" data-fixed="1"><h2>6 模板交叉检查'
             f'<span class="cnt">{len(xcheck)} 项</span></h2>')
    h.append('<p class="lead">通用模板逐条对骨架做覆盖检查，双向都查。'
             '可选标记先按实车配置消解再判缺失。</p>')
    if xcheck:
        h.append('<div class="tblwrap"><table><thead><tr><th style="width:110px">方向</th>'
                 '<th style="width:200px">模板条目</th><th>检查结论与处理</th>'
                 '<th style="width:130px">关联 C</th></tr></thead><tbody>')
        for x in xcheck:
            h.append(f'<tr><td class="item">{esc(x["dir"])}</td>'
                     f'<td class="src">{esc(x["entry"])}</td><td>{esc(x["note"])}</td>'
                     f'<td class="no">{esc(x.get("cid", "—"))}</td></tr>')
        h.append('</tbody></table></div>')
    h.append('</section>')

    # s7 配图
    h.append(f'<section id="s7" data-fixed="1"><h2>7 配图方案'
             f'<span class="cnt">{len(pic)} 类</span></h2>')
    h.append('<div class="tblwrap"><table><thead><tr><th style="width:60px">优先级</th>'
             '<th style="width:210px">来源</th><th style="width:110px">数量</th>'
             '<th>适用内容</th><th style="width:220px">限制</th></tr></thead><tbody>')
    for p in pic:
        h.append(f'<tr><td>{esc(p["pri"])}</td><td class="item">{esc(p["source"])}</td>'
                 f'<td>{esc(p.get("count", ""))}</td><td>{esc(p["use"])}</td>'
                 f'<td class="src">{esc(p.get("limit", ""))}</td></tr>')
    h.append('</tbody></table></div></section>')

    # s8 批次
    h.append(f'<section id="s8" data-fixed="1"><h2>8 撰写批次排序'
             f'<span class="cnt">{len(batch)} 批</span></h2>')
    h.append('<p class="lead">按阻断依赖排，不按章节顺序。批次 1 先出试写稿确认写法与版式。</p>')
    h.append('<div class="flow">')
    for b in batch:
        h.append(f'<div class="step"><div class="t">{esc(b["name"])}</div>'
                 f'<div class="d">{esc(b["content"])}</div>'
                 f'<div class="o">{esc(b.get("dep", ""))}</div></div>')
    h.append('</div></section>')

    # s9 自评
    h.append('<section id="s9" data-fixed="1"><h2>9 验收自评</h2>')
    h.append('<div class="tblwrap"><table class="selfcheck"><thead><tr>'
             '<th style="width:130px">验收标准</th><th style="width:80px">自评</th>'
             '<th>依据</th></tr></thead><tbody>')
    cls_map = {"达标": "ok", "未达标": "no", "存疑": "q"}
    for s in selfc:
        h.append(f'<tr><td>{esc(s["std"])}</td>'
                 f'<td class="{cls_map.get(s["result"], "")}">{esc(s["result"])}</td>'
                 f'<td>{esc(s["basis"])}</td></tr>')
    h.append('</tbody></table></div></section>')

    # s10 台账更正
    if fixes:
        h.append(f'<section id="s10" data-fixed="1"><h2>10 台账需更正事项'
                 f'<span class="cnt">{len(fixes)} 项</span></h2>')
        h.append('<div class="tblwrap"><table><thead><tr><th style="width:230px">文件 / 行</th>'
                 '<th style="width:280px">现记录</th><th>实测结论与建议</th></tr></thead><tbody>')
        for f in fixes:
            h.append(f'<tr><td class="src">{esc(f["loc"])}</td><td>{esc(f["now"])}</td>'
                     f'<td class="ban">{esc(f["fix"])}</td></tr>')
        h.append('</tbody></table></div></section>')

    if m.get("footer"):
        h.append(f'<p class="p" style="margin-top:26px">{esc(m["footer"])}</p>')

    h.append(f'</div><script>{JS}</script></body></html>')

    with open(outpath, "w", encoding="utf-8") as f:
        f.write("\n".join(h))
    return outpath


def build_xlsx(d, outpath):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    m = d["meta"]
    wb = openpyxl.Workbook()

    hdr_fill = PatternFill("solid", fgColor="E1F5EE")
    hdr_font = Font(bold=True)
    wrap = Alignment(vertical="top", wrap_text=True)
    fills = {
        "ok": PatternFill("solid", fgColor="EAF3DE"),
        "warn": PatternFill("solid", fgColor="FAEEDA"),
        "bad": PatternFill("solid", fgColor="FCEBEB"),
        "del": PatternFill("solid", fgColor="F1EFE8"),
        "hold": PatternFill("solid", fgColor="EEEDFE"),
        "mut": PatternFill("solid", fgColor="F1EFE8"),
        "info": PatternFill("solid", fgColor="E6F1FB"),
    }

    def sheet(title, cols, rows, act_col=None, lv_col=None, status_col=None,
              sup_col=None, basis_col=None):
        ws = wb.create_sheet(title)
        ws.append(cols)
        for c in range(1, len(cols) + 1):
            cell = ws.cell(row=1, column=c)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = wrap
        for r in rows:
            ws.append(r)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = wrap
        if act_col:
            for row in ws.iter_rows(min_row=2, min_col=act_col, max_col=act_col):
                for cell in row:
                    cell.fill = fills.get(ACT_CLASS.get(str(cell.value), "mut"), fills["mut"])
        if lv_col:
            for row in ws.iter_rows(min_row=2, min_col=lv_col, max_col=lv_col):
                for cell in row:
                    cell.fill = fills.get(LV_CLASS.get(str(cell.value), "mut"), fills["mut"])
        if status_col:
            for row in ws.iter_rows(min_row=2, min_col=status_col, max_col=status_col):
                for cell in row:
                    if str(cell.value) == "需客户补":
                        cell.fill = fills["bad"]
        if sup_col:
            for row in ws.iter_rows(min_row=2, min_col=sup_col, max_col=sup_col):
                for cell in row:
                    cell.fill = fills.get(SUP_CLASS.get(str(cell.value), "mut"), fills["mut"])
        if basis_col:
            for row in ws.iter_rows(min_row=2, min_col=basis_col, max_col=basis_col):
                for cell in row:
                    cell.fill = fills.get(BASIS_CLASS.get(str(cell.value), "mut"), fills["mut"])
        widths = [10, 8, 30, 14, 46, 34, 14, 12]
        for i, w in enumerate(widths[:len(cols)], 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ws.max_row}"
        return ws

    # 首行说明：骨架模式
    ws0 = wb.active
    ws0.title = "说明"
    info = [
        ("项目", m.get("project", "")),
        ("骨架模式", m["skeletonMode"]),
        ("骨架来源", m["skeletonSource"]),
        ("手册定位", m.get("manualRole", "")),
        ("数值基准", m.get("valuePriority", "")),
        ("通用模板", m.get("template", "")),
        ("编制日期", m.get("date", "")),
        ("交付范围", m.get("scope", "")),
        ("", ""),
        ("下游用法", "om-draft-writer 读「目录大纲」表的章节号与标题逐节撰写，"
                     "并参考「补充项」表把参考源可借内容并入对应小节；"
                     "DTP 读「配图需求」表找图；客户答复走「阻断清单」表"),
    ]
    ws0.append(["项", "值"])
    for k, v in info:
        ws0.append([k, v])
    for c in (1, 2):
        ws0.cell(row=1, column=c).fill = hdr_fill
        ws0.cell(row=1, column=c).font = hdr_font
    ws0.column_dimensions["A"].width = 16
    ws0.column_dimensions["B"].width = 96
    for row in ws0.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = wrap

    # 目录大纲
    rows = []
    for s in d.get("sections", []):
        rows.append([s["no"], s.get("level", ""), s["title"], s["act"],
                     s["point"], s.get("src", ""), s.get("block", "—"),
                     s.get("batch", "")])
    sheet("目录大纲", ["章节号", "层级", "标题", "处置", "改写要点",
                      "引用来源", "阻断编号", "撰写批次"], rows, act_col=4)

    # 补充项
    rows = []
    for s in d.get("supplements", []):
        rows.append([s["target"], s["source"], s.get("loc", ""), s["content"],
                     s["verdict"], s.get("basis", "—"), s.get("point", ""),
                     s.get("block", "—")])
    sheet("补充项", ["目标小节", "参考源", "定位", "补充内容", "判定", "依据",
                    "改写要点/不适用理由", "阻断编号"], rows, sup_col=5, basis_col=6)

    # 术语基准
    rows = []
    for t in d.get("terms", []):
        rows.append([t["suggest"], t.get("banned", "—"), t.get("status", "已定"),
                     t.get("evidence", ""), t.get("basis", "—"), t.get("note", "")])
    if rows:
        sheet("术语基准", ["建议用词", "禁用/易混", "状态", "各源用词（次数/统一度）",
                          "依据", "备注/待确认什么"], rows, sup_col=3)

    # 阻断清单
    rows = []
    order = {"P0": 0, "P1": 1, "P2": 2}
    for b in sorted(d.get("blockers", []), key=lambda x: order.get(x.get("level", "P2"), 9)):
        rows.append([b["level"], b["id"], b["item"], b["impact"],
                     b.get("scope", ""), b.get("ask", "")])
    sheet("阻断清单", ["级别", "编号", "事项", "影响说明", "涉及章节", "需客户答复"],
          rows, lv_col=1)

    # 配图需求
    rows = []
    for p in d.get("pictures", []):
        rows.append([p.get("chapter", "—"), p["use"], p["source"], p.get("status", "已有")])
    sheet("配图需求", ["章节号", "配图用途", "可用来源", "状态"], rows, status_col=4)

    wb.save(outpath)
    return outpath


def main():
    ap = argparse.ArgumentParser(description="data.json → HTML + xlsx（同源）")
    ap.add_argument("data", help="data.json 路径")
    ap.add_argument("-o", "--out", required=True, help="输出目录")
    ap.add_argument("--only", choices=["html", "xlsx"], help="只出一种")
    ap.add_argument("--name", help="输出文件名主干；缺省用 meta.title")
    args = ap.parse_args()

    if not os.path.exists(args.data):
        print(f"数据文件不存在: {args.data}", file=sys.stderr)
        return 2

    with open(args.data, encoding="utf-8") as f:
        d = json.load(f)

    for k in ("meta",):
        if k not in d:
            print(f"data.json 缺必需键: {k}", file=sys.stderr)
            return 2
    for k in ("skeletonMode", "skeletonSource", "title"):
        if k not in d["meta"]:
            print(f"meta 缺必需键: {k}", file=sys.stderr)
            return 2

    os.makedirs(args.out, exist_ok=True)
    stem = args.name or d["meta"]["title"].replace(" ", "_")

    if args.only != "xlsx":
        p = build_html(d, os.path.join(args.out, f"{stem}.html"))
        print("WROTE", p)
    if args.only != "html":
        p = build_xlsx(d, os.path.join(args.out, f"{stem}.xlsx"))
        print("WROTE", p)

    sec = d.get("sections", [])
    print(f"节 {len(sec)} / 章 {len(d.get('chapters', []))} / "
          f"新增 {len(d.get('newSections', []))} / 阻断 {len(d.get('blockers', []))}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
