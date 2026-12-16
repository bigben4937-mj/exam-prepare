# -*- coding: utf-8 -*-
"""把 docx 抽成结构化 JSON：正文段落与表格单元格按文档顺序编号，另附题号索引。

用法： python -I extract_doc.py 学生卷.docx [--out extract.json]
输出： {source, blocks: [{i, kind, style, text}], questions: [{no, block, excerpt}]}
"""
import argparse
import json
import os
import re
import sys

import sys as _sys
from pathlib import Path as _Path
try:
    from docx import Document
except ImportError:  # 未装 python-docx 时回退 exam-prepare 随包依赖（独立使用本子技能时无此目录，照常报错）
    _sys.path.append(str(_Path(__file__).resolve().parents[3] / "vendor"))
    from docx import Document

from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

# 题号形态：1. / 1、 / 1． / (1) / 第1题 等，覆盖大题与小问
QNO = re.compile(r"^\s*(第?\s*(?:\d{1,2}|[一二三四五六七八九十]{1,3})\s*[、.．,)，]|[(（]\s*\d{1,2}\s*[)）])\s*")


def iter_paragraphs(doc):
    """按文档顺序产出段落；表格逐单元格展开，合并单元格只取一次。"""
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


def main():
    for _stream in (_sys.stdout, _sys.stderr):  # 中文 Windows 的管道默认 GBK：统一 UTF-8 输出，写不出的字符替换掉
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--out", default=None, help="输出 JSON 路径，缺省打印到 stdout")
    args = ap.parse_args()

    doc = Document(args.docx)
    blocks = []
    questions = []
    for i, p in enumerate(iter_paragraphs(doc)):
        text = p.text
        style = ""
        try:
            style = p.style.name or ""
        except Exception:
            pass
        blocks.append({"i": i, "kind": "para", "style": style, "text": text})
        m = QNO.match(text)
        if m and len(text.strip()) > 2:
            questions.append(
                {"no": m.group(1).strip(" 、.．,)，(（"), "block": i, "excerpt": text.strip()[:60]}
            )

    result = {"source": args.docx, "blocks": blocks, "questions": questions}
    payload = json.dumps(result, ensure_ascii=False, indent=1)
    if args.out:
        parent = os.path.dirname(os.path.abspath(args.out))
        os.makedirs(parent, exist_ok=True)
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(payload)
        print(f"blocks={len(blocks)} questions={len(questions)} -> {args.out}")
    else:
        sys.stdout.write(payload)


if __name__ == "__main__":
    main()
