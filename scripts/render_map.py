# -*- coding: utf-8 -*-
"""把 JSON spec 渲染成思维导图 PNG（封装子技能 powerfocus_example 的 mm_engine.render）。

用法： python render_map.py spec.json
spec 字段与 mm_engine.render 一致：key / title / subtitle / root / legend / out / left / right；
节点为嵌套数组——分支 [文本, 色号, [子节点]]，叶 [文本, []]，色号 a–g 见 mm_engine.PALETTE。
本技能自己的命令（kp weakmap 等）把 spec 写成 JSON 再调这里；Agent 手工画知识导图时
按子技能 SKILL.md 的 Step 4 复制 mindmap_template.py 填 SPECS 即可，不必经过本脚本。
需要 Pillow 与中文字体（Windows：微软雅黑；macOS：苹黑等，见 mm_engine 的字体回退）。
"""
import json
import os
import sys

sys.dont_write_bytecode = True  # 不在技能目录里留 __pycache__
for _stream in (sys.stdout, sys.stderr):  # 中文 Windows 的管道默认 GBK：统一 UTF-8 输出
    if hasattr(_stream, 'reconfigure'):
        _stream.reconfigure(encoding='utf-8', errors='replace')

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), 'skills', 'powerfocus_example', 'scripts'))
try:
    from mm_engine import render
except ImportError as error:
    print('渲染引擎不可用：%s（缺 Pillow？运行 pip install pillow，或改用自带 Pillow 的解释器，如 zcode-python）' % error)
    sys.exit(2)

if len(sys.argv) != 2:
    print('用法： python render_map.py spec.json')
    sys.exit(2)
with open(sys.argv[1], encoding='utf-8-sig') as f:
    spec = json.load(f)
render(spec)
