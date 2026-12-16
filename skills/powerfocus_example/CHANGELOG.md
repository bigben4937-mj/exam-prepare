# Changelog

## 0.1.0 — 2026-12-06

- 首版。四步流水线(SKILL.md):提取 → 精读 → 布局 → 渲染 + 逐张 QA。
- 脚本:`extract_text.py`(.pptx 标准库提取,UTF-8 stdout 修复)、`ppt_bin_extract.py`
  (老版 .ppt 文本原子扫描)、`mm_engine.py`(双侧思维导图引擎 `render(spec)`)、
  `mindmap_template.py`(spec 模板)。
- 深度参考 `references/extraction-and-qa.md`:.ppt 二进制原子表、字形黑白名单、
  布局不变量、spec 括号语法(`))]],`)。
- 实测:19 份课件(含 2 份老版 .ppt)全部通过逐张目检。
