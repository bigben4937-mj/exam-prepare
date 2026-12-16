# -*- coding: utf-8 -*-
"""按批改计划在试卷副本上回写红色批注。

用法： python -I mark_paper.py --paper 学生卷.docx --plan marking.json --out 批改卷.docx
       [--author paper-marker] [--no-total] [--overwrite]

计划字段见 SKILL.md 第 4 节。脚本只做定位与回写，不做判分。
定位失败的题不写入，并在 stdout 的 JSON warnings 里报出，便于改计划后从原卷重跑。
"""
import argparse
import copy
import json
import os
import sys

import sys as _sys
from pathlib import Path as _Path
try:
    from docx import Document
except ImportError:  # 未装 python-docx 时回退 exam-prepare 随包依赖（独立使用本子技能时无此目录，照常报错）
    _sys.path.append(str(_Path(__file__).resolve().parents[3] / "vendor"))
    from docx import Document

from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run

RED = RGBColor(0xC0, 0x00, 0x00)


# ---------- 段落遍历与文本定位 ----------

def iter_paragraphs(doc):
    seen = set()
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            for cell in Table(child, doc)._cells:
                key = id(cell._tc)
                if key in seen:
                    continue
                seen.add(key)
                for p in cell.paragraphs:
                    yield p


def para_text(p):
    return "".join(r.text for r in p.runs)


def norm_with_map(s):
    """去空白后的字符串 + norm 下标 -> 原文下标 映射。"""
    chars, mapping = [], []
    for i, ch in enumerate(s):
        if not ch.isspace():
            chars.append(ch)
            mapping.append(i)
    return "".join(chars), mapping


def norm(needle):
    return "".join(c for c in needle if not c.isspace())


def find_span(p, needle, min_orig=0):
    """在段落中找 needle（忽略空白差异），返回 (start, end) 原文下标；min_orig 之后优先。"""
    if not needle:
        return None
    text = para_text(p)
    big, m = norm_with_map(text)
    small = norm(needle)
    if not small:
        return None
    pos = 0
    fallback = None
    while True:
        j = big.find(small, pos)
        if j < 0:
            return fallback
        s_orig = m[j]
        e_orig = m[j + len(small) - 1] + 1
        if s_orig >= min_orig:
            return (s_orig, e_orig)
        if fallback is None:
            fallback = (s_orig, e_orig)
        pos = j + 1


# ---------- run 切分与样式 ----------

def split_run(p, run, offset):
    """把 run 在 offset 处切成两个，返回后半段新 Run。"""
    new_r = copy.deepcopy(run._r)
    run._r.addnext(new_r)
    new_run = Run(new_r, p)
    tail = run.text[offset:]
    run.text = run.text[:offset]
    new_run.text = tail
    return new_run


def style_span(p, start, end, color=RED, strike=True):
    """对段落原文 [start, end) 区间套用红字/删除线；必要时切分跨界 run。"""
    for boundary in (start, end):
        pos = 0
        for r in list(p.runs):
            a, b = pos, pos + len(r.text)
            pos = b
            if a < boundary < b:
                split_run(p, r, boundary - a)
                break
    pos = 0
    styled = []
    for r in p.runs:
        a, b = pos, pos + len(r.text)
        pos = b
        if b <= a:
            continue
        if a >= start and b <= end:
            r.font.color.rgb = color
            r.font.strike = strike
            styled.append(r)
    return styled


def prepend_run(p, text, color=RED, bold=True):
    """在段落最前面插入一个 run（题号得分徽标用）。"""
    run = p.add_run(text)
    run.font.color.rgb = color
    run.font.bold = bold
    el = run._r
    p._p.remove(el)
    pPr = p._p.find(qn("w:pPr"))
    if pPr is not None:
        pPr.addnext(el)
    else:
        p._p.insert(0, el)
    return run


def append_run(p, text, color=RED, bold=True):
    run = p.add_run(text)
    run.font.color.rgb = color
    run.font.bold = bold
    return run


# ---------- 主流程 ----------

def main():
    for _stream in (_sys.stdout, _sys.stderr):  # 中文 Windows 的管道默认 GBK：统一 UTF-8 输出，写不出的字符替换掉
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("--paper", required=True, help="学生作答卷（原卷，只读）")
    ap.add_argument("--plan", required=True, help="批改计划 JSON")
    ap.add_argument("--out", required=True, help="批改后输出 docx")
    ap.add_argument("--author", default="paper-marker")
    ap.add_argument("--no-total", action="store_true", help="不在卷首写总分行")
    ap.add_argument("--overwrite", action="store_true")
    args = ap.parse_args()

    if os.path.exists(args.out) and not args.overwrite:
        print(json.dumps({"ok": False, "error": f"输出已存在：{args.out}（用 --overwrite 或换名）"},
                         ensure_ascii=False))
        sys.exit(2)

    with open(args.plan, encoding="utf-8") as f:
        plan = json.load(f)
    questions = plan.get("questions", [])

    doc = Document(args.paper)
    paras = list(iter_paragraphs(doc))
    texts = [para_text(p) for p in paras]
    norm_texts = [norm(t) for t in texts]
    norm_maps = [norm_with_map(t)[1] for t in texts]

    warnings = []
    annotated = 0
    comments = 0

    def locate_anchor(anchor):
        """返回 (段下标, 命中原文起点)，找不到返回 (None, None)。"""
        a = norm(anchor)
        for i, t in enumerate(norm_texts):
            if a and a in t:
                j = t.find(a)
                return i, norm_maps[i][j]
        return None, None

    def locate_after(par_idx, needle):
        """从 par_idx 段向后找 needle；找不到再全卷找。返回 (段下标, (s,e)) 或 (None, None)。"""
        if not needle:
            return None, None
        order = list(range(par_idx, len(paras))) + list(range(0, par_idx))
        for i in order:
            hit = find_span(paras[i], needle, min_orig=0 if i != par_idx else 0)
            if hit:
                return i, hit
        return None, None

    # 批注挂在 span 与徽标 run 上；先收集，逐题提交
    for q in questions:
        no = str(q.get("no", "?"))
        anchor = q.get("anchor", "")
        full = q.get("full")
        got = q.get("got")
        verdict = q.get("verdict", "wrong")

        par_idx, _ = locate_anchor(anchor)
        if par_idx is None:
            warnings.append(f"题{no}: anchor 未找到（{anchor[:30]}…），本题未标注")
            continue

        styled_runs = []
        badge = prepend_run(paras[par_idx], f"【{got}/{full}】")
        styled_runs.append(badge)

        if verdict != "correct":
            span_i, span = locate_after(par_idx, q.get("student_text", ""))
            if span is None:
                warnings.append(f"题{no}: student_text 未找到（{str(q.get('student_text'))[:30]}…），仅写徽标与更正")
            else:
                styled_runs.extend(style_span(paras[span_i], span[0], span[1]))
                target = paras[span_i]
            correction = q.get("correction")
            if correction:
                append_run(target if span else paras[par_idx], f" → {correction}")
        if q.get("comment"):
            try:
                doc.add_comment(runs=styled_runs, text=str(q["comment"]), author=args.author,
                                initials=args.author[:2].upper() or "PM")
                comments += 1
            except Exception as exc:  # 批注失败不阻断其余标注
                warnings.append(f"题{no}: 批注写入失败（{exc}）")
        annotated += 1

    if not args.no_total:
        total, full_score = plan.get("total_score"), plan.get("full_score")
        if total is not None:
            first = paras[0] if paras else None
            try:
                tp = first.insert_paragraph_before("") if first is not None else doc.add_paragraph("")
            except Exception:
                tp = doc.add_paragraph("")
            r = tp.add_run(f"卷面总分：{total} / {full_score}　— {args.author} 自动批改")
            r.font.color.rgb = RED
            r.font.bold = True

    os.makedirs(os.path.dirname(os.path.abspath(args.out)) or ".", exist_ok=True)
    doc.save(args.out)
    print(json.dumps({"ok": True, "out": args.out, "annotated": annotated,
                      "comments": comments, "warnings": warnings}, ensure_ascii=False))


if __name__ == "__main__":
    main()
