---
name: powerfocus_example
description: Summarize teaching/training decks and draw a knowledge mind-map per deck. Use when the user sends courseware (.pptx or legacy .ppt, one file or a batch) and asks for key points, a summary, a knowledge framework, or a mind map (思维导图/导图/重点总结/辅助理解). Full-text extraction uses the Python standard library only — no python-pptx, LibreOffice or Node. Not for page-level audits of business decks (use the page-review skill for those).
license: MIT
compatibility: Needs Python 3.8+ (stdlib) for extraction, plus Pillow 9+ and one CJK TrueType font (Microsoft YaHei on Windows, PingFang on macOS) to draw the PNG. If the image side is unavailable, deliver the digest only and say so.
metadata:
  version: 0.1.0
---

> **在 exam-prepare 里使用（A 段 · 课件→考点）**：本文件是 exam-prepare 的子技能文档，全文精读与 ★ 分级规则以下文原文为准。三点链路约定：① 下文的 `<skill>` 指 `exam-prepare/skills/powerfocus_example/`；全文提取用 exam-prepare 的 `exam_prepare.py deck` 落盘到工作目录 `courseware/<课件名>.txt`（避开 shell 重定向的编码问题；老版 .ppt 的母版占位噪声一并过滤），不要把提取产物写进课件所在的源文件夹。② 考点摘要是链路交接物，命名 `courseware/<课件名>.digest.md`：`##` 小节标题，每条 `- ★? 关键词：属性 [pN]`——★ 只照抄课件自己的 教学重点/能力要求/本章小结 分级，`[pN]` 取自提取文本的 SLIDE 标记；知识导图按本文 Step 4 渲染，`out` 指到 courseware/。③ 画完导图不是终点：还要 `kp skeleton` 生成考点台账、`kp apply` 整理确认，A 段才算完成——见 exam-prepare 的 `SKILL.md` 与 `references/pipeline.md`。调用统一用 `$exam-prepare`。

# powerfocus_example: full text → graded digest → two-sided mind map

**Purpose**: turn courseware decks into (a) one clean two-sided mind-map PNG per deck and (b) a
key-point digest whose ★ marks follow the deck's own mastery grading.
Pipeline: extract full text → read it all → plan the tree → render → visually QA → deliver.
Proven on 19 decks (course chapters 1–5, 418 pages; mixed sample set, 14 decks incl. 2 legacy .ppt).

## Hard rules

1. **Extract before reading.** Deck text comes only from the bundled extractors
   (`scripts/extract_text.py` for .pptx, `scripts/ppt_bin_extract.py` for legacy .ppt).
   Never summarize from filenames or slide titles alone.
2. **Read everything you summarize.** Read each deck's extracted text in full before writing its
   digest or spec. Batch tasks are still one-by-one — no title-only shortcuts.
3. **Honest typing.** If a deck is a template, a brand promo, or a bare outline (placeholder text
   dominates), map its structure and state "no substantive knowledge points" in the subtitle,
   legend and digest. Never invent content.
4. **★ = the deck's own grading.** Copy 掌握/熟悉/了解 levels only from the deck's
   教学重点 / 能力要求 / 本章小结 pages. Never rank from your own judgment.
5. **QA every image visually.** View each generated PNG yourself; no sampling, no subagent.
6. **Contain your writes.** Outputs go next to the source deck, or into a dedicated `*_out/`
   directory when the decks live in a test-fixture / code-project tree. Run Python with `-I`;
   write scripts with the file tool, never heredocs (heredocs truncate on Windows Git Bash).

## Step 0 — environment check (once per session)

| need | check | if missing |
|---|---|---|
| Python 3.8+ | `command -v zcode-python \|\| command -v python3` | report; do not install heavy deps |
| Pillow | `python -c "import PIL"` | digest-only delivery |
| CJK font | `ls C:/Windows/Fonts/msyh.ttc` | macOS: PingFang; else stop |

All scripts live in this skill's `scripts/`; run them by absolute path with `-I`.

## Step 1 — extract full text

```bash
# .pptx
python -I <skill>/scripts/extract_text.py "deck.pptx" > deck.txt 2>&1
# legacy .ppt (binary PowerPoint 97-2003)
python -I <skill>/scripts/ppt_bin_extract.py "deck.ppt" > deck.txt 2>&1
```

Verify each file: `grep -a TOTAL deck.txt` (page count) and `grep -ac UnicodeEncodeError deck.txt`
(must be 0). For .ppt, strip master-template noise afterwards:

```bash
sed -i '/单击此处编辑/d; /^第[二三四五]级$/d; /^\*$/d' deck.txt
```

⚠ Both extractors force UTF-8 stdout on purpose — never remove that line (Windows redirect
defaults to GBK and dies mid-file on private-use glyphs). Details: `references/extraction-and-qa.md`.

## Step 2 — read and distill

1. First read the deck's own orientation pages (教学重点 / 能力要求 / 本章小结 / 作业) →
   this gives the grading you will mark with ★.
2. Read the rest in full. Note formulas, contrast pairs (内存 vs 外存 style tables) and worked
   examples — they are exam gold and belong in the digest.
3. Per deck pick **2–4 main branches per side**; leaf text **≤ 28 full-width chars**.
4. Batch mode: repeat per deck; never merge decks into one map.

## Step 3 — plan the tree

- **Left half = narrative spine** (history, concepts, classification, application);
  **right half = hard core** (architecture, principles, formulas, worked procedures) with the ★
  branches.
- Total depth ≤ 4 (root → branch → group → leaf). Keep the two sides' leaf-row counts within
  ~±5 — migrate a whole group to the other side to rebalance rather than shrinking fonts.
- Fixed 7-color palette (assign one per branch):
  amber `B45309` · teal `0F766E` · green `15803D` · blue `1D4ED8` · rose `BE123C` ·
  violet `6D28D9` · slate `334155`. ★ branches get blue/rose.
- Legend line (bottom): what ★ means + the 了解/熟悉/掌握 split. Subtitle: page count and
  extraction method ("依据 .ppt 全文提取整理").

## Step 4 — render

Copy `scripts/mindmap_template.py`, fill `SPECS` (one dict per deck; fields
`key/title/subtitle/root/legend/colors/left/right/out`; tree nodes `[text, colorkey, [children]]`,
leaf = `[text]`), then run it. The engine handles tidy layout, mirrored left half, bezier links,
2× supersampling and LANCZOS downscale.

## QA checklist (every image, every time)

1. View the PNG: missing glyphs (tofu boxes), connector landing points, text overflow, side balance.
2. Glyph blacklist: `↔` (YaHei lacks it → use `/`), superscripts (`10⁻⁶` → `10^-6`).
   Verified safe: `→ · ★ ≥ Ω π × ° ≤`.
3. Spec syntax: a leaf that is the **last child of a group** needs the closing run `))]],`.
   Before running, `grep -n '")]]' mindmap_specs.py` and eyeball each hit.
4. Bad proportions (one side much shorter, canvas skewed) → fix the branch distribution in Step 3,
   never shrink font sizes.

## Delivery

- Mind map: cite each PNG exactly once, right after its digest section.
- Digest: one section per deck, 3–6 bullets, ★ grading copied from the deck; template/promo decks
  explicitly marked as such.
- Batch close: success/fail list, output directory, note that new decks only need one more spec.

## Pitfalls (fast list — full detail in references/extraction-and-qa.md)

| pitfall | symptom | fix |
|---|---|---|
| stdout defaults to GBK | extraction silently stops mid-file | keep the UTF-8 reconfigure line; verify 0 Tracebacks |
| heredoc-authored scripts | truncated file | use the file-write tool |
| untrusted input dirs | code injection | `python -I`; scripts live outside data dirs |
| spaces/parens in filenames | whole command fails | quote full paths; avoid `\\`-inside-quotes concatenation |
| no Node on the machine | SVG/browser render chain broken | Pillow only; never route through SVG |
| `.ppt` opened as zip | immediate failure | route by extension to `ppt_bin_extract.py` |

## Files in this skill

```
SKILL.md                        this workflow
references/extraction-and-qa.md deep reference: parsing, binary .ppt atoms, glyphs, layout invariants
scripts/extract_text.py         .pptx → text (stdlib zipfile + ElementTree)
scripts/ppt_bin_extract.py      legacy .ppt → text (text-atom scan)
scripts/mm_engine.py            render(spec): tidy tree + mirrored halves + bezier links
scripts/mindmap_template.py     copy me, fill SPECS, run
```
