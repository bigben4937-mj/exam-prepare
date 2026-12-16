# -*- coding: utf-8 -*-
"""Mind-map spec template — copy me, fill SPECS, run:

    python -I mindmap_template.py

One SPECS entry = one deck = one PNG. Tree node shapes:
    branch: ["branch text", "colorkey", [children...]]     colorkey: a-g, see mm_engine.PALETTE
    group : N("group text", N("leaf"), N("leaf"), ...)      N(text, *children)
    leaf  : N("leaf text")
Rules: left half = narrative spine, right half = hard core (+ ★ branches);
leaf text <= 28 full-width chars; keep both sides' leaf-row counts within ~±5.
Syntax gotcha: a group that is the LAST child of a branch closes with  ))]],
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from mm_engine import render, PALETTE, N

OUT_DIR = "."  # deliver next to the deck, or a dedicated out dir for fixture sets

SPECS = [
    {
        "key": "demo",
        "title": "示例课件 · 知识思维导图",
        "subtitle": "依据课件 N 页整理",
        "root": "示例\n课程章节",
        "legend": "★ = 考试要求「掌握」: §2 功能 · §3 原理 ｜ 其余: 了解/熟悉",
        "colors": PALETTE,
        "out": os.path.join(OUT_DIR, "示例课件-思维导图.png"),
        "left": [
            ["§1 基础概念", "a", [
                N("起源与发展",
                  N("阶段一: 特征概括"),
                  N("阶段二: 特征概括")),
                N("定义: 一句话核心定义")]],
            ["§2 分类与应用", "b", [
                N("三种分类",
                  N("按 X: 甲·乙·丙"),
                  N("按 Y: 子·丑")),
                N("典型应用: 场景一·场景二 ★主流")]],
        ],
        "right": [
            ["★ §3 系统组成", "d", [
                N("组件一",
                  N("职责: 一句话"),
                  N("要点: 一句话")),
                N("组件二: 一句话")]],
            ["★ §4 工作原理", "e", [
                N("核心公式: R = B·log2M"),
                N("流程四步: 一→二→三→四")]],
        ],
    },
]

for spec in SPECS:
    render(spec)
