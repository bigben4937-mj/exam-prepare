# Reference: extraction, layout invariants, QA details

Companion to SKILL.md. Read only when a step behaves unexpectedly or you need to adapt the scripts.

## 1. .pptx extraction (scripts/extract_text.py)

Pure stdlib — `zipfile` + `xml.etree.ElementTree`. No python-pptx.

- Slide order: sort `ppt/slides/slideN.xml` by the integer in the filename (string sort breaks at 10).
- Text: walk paragraphs `<a:p>` (namespace `http://schemas.openxmlformats.org/drawingml/2006/main`),
  join all `<a:t>` descendants per paragraph, keep non-empty lines. This preserves the visual
  line order better than dumping every `a:t`.
- Notes: `ppt/notesSlides/notesSlideN.xml` is optional; drop bare digit lines (page-number
  placeholders) before printing.
- **First line of the script**: `sys.stdout.reconfigure(encoding="utf-8", errors="replace")`.
  Windows redirects stdout to GBK; private-use glyphs (`\uf053`, `\uf077` — common in old
  equation/Wingdings runs) raise `UnicodeEncodeError` and the extraction dies mid-file with the
  rest of the output missing. Always re-verify with `grep -ac UnicodeEncodeError deck.txt`.
- Print `TOTAL_SLIDES=N` first so the digest can cite an accurate page count.

## 2. legacy .ppt extraction (scripts/ppt_bin_extract.py)

Binary PowerPoint 97-2003 (OLE compound file). Both extractable text atoms live in the
PowerPoint Document stream; a linear scan for their 8-byte record headers recovers text in
roughly document order:

| atom | recType (LE bytes at offset +2..+3) | encoding | instance guard (byte 0) |
|---|---|---|---|
| TextCharsAtom | `A0 0F` | UTF-16LE | `00/20/22` (byte 1 must be `00`) |
| TextBytesAtom | `A8 0F` | ANSI — cp936 for zh decks | `24` (byte 1 must be `00`) |

- Read recLen at +4..+7; decode only when `0 < recLen <= remaining` (and even for UTF-16),
  cap at 200000 — this kills almost all false header hits inside compressed media.
- `\r` and `\x0b` inside records are soft breaks → newline.
- Master-placeholder noise lines to filter afterwards: `单击此处编辑母版…`, `第[二三四五]级`,
  bare `*`, institutional signature lines.
- Quality expectation: bullets and headings survive; text inside grouped shapes may reorder.
  Good enough for distillation, not for page-accurate audits.

## 3. Layout invariants (scripts/mm_engine.py)

Two-sided tidy tree. Per side: leaves stack; a parent's box centers on its children's span;
x advances outward from the root box edge, staggered by parent width.

- Mirroring: left-half nodes right-align text (`anchor="rm"`) and depth-3 bullets sit on the
  right edge **facing the parent**, so bezier links land on the bullet — landing anywhere else
  produces the "empty hook" curl artifact.
- Connectors: cubic bezier with both control points at the horizontal midpoint; widths
  root→branch 4.5px, branch→group 3px, group→leaf 2px (leaf links use the 55%-white blend of the
  branch color).
- Levels: depth 0 root (25pt bold), 1 branch (18pt bold), 2 group (16pt, bold iff it has
  children), ≥3 leaf (14.5pt + square bullet). Depth ≤2 draw as rounded rects (branch = solid
  color + white text; group = 88% tint + dark text + 35%-tint outline).
- Render at S=2 supersample, LANCZOS-resize to 1.4× — keep both factors; lowering S gives
  jagged CJK strokes, lowering FINAL bloats the file.
- Canvas: `W = margins + left_extent + root_w + right_extent`, `H = top + max(side_totals) +
  bottom`; each side stack centers on `H/2`, so an unbalanced spec shows up as white space on
  one side — fix the spec, not the fonts.

## 4. Spec authoring (the `))]],` grammar)

Node shapes: branch `[text, "colorkey", [children]]`, group/leaf `N(text, *children)` i.e.
`[text, [children]]`.

The recurring closing run when the last thing in a branch is a **group whose last child is a
leaf**:

```python
  ["§2.4 典型的操作系统", "c", [
    N("DOS: 单用户·命令行"),
    N("Windows: 图形界面"),
    N("分组节点",
      N("叶一"),
      N("叶二"))]],      # ) leaf  ) group  ] children  ] branch
```

After writing a spec file, run `grep -n '")]]' specs.py` and eyeball every hit — this one
pattern caused every syntax error in 19 decks of practice.

## 5. Glyph safety (Microsoft YaHei, bold included)

Safe: `→ ← ↑ ↓ · ★ ☆ ≥ ≤ ≈ ± × ÷ ° π Ω ‰ ①`、CJK punctuation、full-width `｜`。
Broken (renders as tofu): `↔` (use `/`), superscript/subscript digits (`10⁻⁶` → `10^-6`),
rare math (≙ ⨁). When unsure, substitute ASCII before rendering; the QA view is the backstop.

## 6. QA protocol

1. View every PNG with the vision tool — 19/19 practice decks were checked; sampled QA missed
   nothing because layout is deterministic, but glyph substitution is not.
2. Check in this order: tofu boxes → connector landing → text overflow → side balance →
   title/legend fit at the bottom (legend is centered; very narrow canvases can clip it —
   shorten the legend instead of shrinking the font).
3. If a deck's map looks empty next to its page count, the extraction probably crashed —
   re-check `TOTAL_SLIDES` against the deck and rerun Step 1.
