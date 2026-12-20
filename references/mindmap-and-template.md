# 增量作业手册：思维导图作课件 · 模板卷定范围 · 渲染核验

本文是 [pipeline.md](pipeline.md) 的增量：不改原流程和跨段铁律，只补三种情况下的实测做法，遇到时再读。

- 源材料不是能直接 `deck` 的 PPT：思维导图（PNG / markmap 导出的 HTML）、公式很多的 PPT（文本提取会丢公式）——§1；
- 用户附了往年卷、样卷当模板——§2；
- 进到"构建两卷 → 渲染 → 逐页核验 → 回填 `observed`"——§3～§4；交付与宿主问题——§5～§6。

内容来自 2026-12-19 的两次实跑（高等数学上：5 个 PPTX + 往年卷；计算机与网络基础：5 张思维导图 + 往年卷），标"实跑"的数字、提示语和修法都是当时看到的。`<skill_dir>`、`<工作目录>` 与原手册同义；数据格式上的增量同时写进了 [chain-format.md](chain-format.md)。

## 1 A 段增量：源不是标准 PPT

### 1.1 思维导图当课件

导图本身就是"整理到一半的考点摘要"，所以不跑 `deck`（它只认 `.pptx/.ppt/.pptm/.ppsx`），读图写 digest，再照常 `kp skeleton → kp apply`。

1. **读图**：整张图一次读不清就切块放大。实跑：4 张导图各切成左右两半、放大后存成 `maps/<章>_L.png`、`maps/<章>_R.png` 再读；2200×2000 的一张直接读。带 markmap `.html` 的先读 HTML 里的大纲文本（层级和页码标注都在），PNG 只用来核对"核心 / 主线"这类标注挂在哪一层。
2. **写 digest**：格式不变（[chain-format.md](chain-format.md)），三处不同：
   - 首行的页数说明写明来源和页码口径：`原课件 95 页 · 依据思维导图（第三章 信息与计算机.mindmap.png）整理，页码为导图上标注的原课件页码`；
   - `[pN]` 只抄导图上真实标注的原课件页码，没标的条目不带；
   - ★ 只给导图自己标了"核心 / 主线"的条目（副标题、分支标题）。导图没有"教学重点 / 能力要求 / 本章小结"页，骨架替 ★ 条目写入的 evidence（"课件 ★：教学重点/能力要求/本章小结的掌握分级"）对导图不成立，补丁里逐条重写 `level` 与 `evidence`。
3. **骨架**：`kp skeleton` 找不到同名课件文件，deck 是 `{"file": "<digest 名>", "path": "", "pages": null}`，并提示"课件 D1 未知总页数"；考点页码直接来自 digest 的 `[pN]`。骨架按 digest 的文件路径排序编号，中文数字按码点排（一 < 三 < 二 < 五 < 四），实跑里 K 号的章节顺序是 第一章、第三章、第二章、第五章、第四章。K 号只是稳定编号，蓝图用的是板块名，不必纠正；介意的话给导图的 digest 文件名加 `01-` 这类可排序前缀（源是 PPT 时不要加，骨架要靠同名对上课件）。
4. **一个补丁整理完**：`decks` 补文件名、路径、页数，`sections` 改板块名，`set` 定层级与依据，`merge` / `remove` 归并，`excluded` 记不考的内容，最后 `confirm_all`。`decks` 的写法见 [chain-format.md](chain-format.md) 末节；`pages` 填导图页脚标注的原课件总页数，只用来校验考点页码不越界，补上后 `status` 不再提示。
5. **层级依据**：导图自己没有分级时，最硬的依据是"往年卷考过"（高频），其次是导图的强调（重点），其余常规；`evidence` 写明是哪一种，如"导图副标题称为主线（程序存储·程序控制）；往年卷选择题、简述题考二进制编码与硬件组成"。这是归纳，不是教师给的分级，交付说明里要写。
6. **`excluded` 记三类**：各章"本章框架 / 知识结构"这类目录性叶子（不能单独出题）、课程导言、往年卷考过而导图没覆盖的考点（写明属于没整理的章节，见 §2）。

门槛不变：`status` 的 A 段"完成"（草稿为 0；"未知总页数""没有课件页码"这类提示不阻塞，但要补到不用提示为止）。

### 1.2 公式多的 PPT：文本提取不够时

- `deck` 只抽普通文本，幻灯片里的公式（OMML 的 `m:t`）整段丢失。写个十几行的小脚本，按页把 `a:t` 与 `m:t` 按文档顺序抽到 `courseware/<课件名>.full.txt`，digest 里的公式以它为准。实跑：5 章课件各补抽 1 份；digest 仍按 `<课件名>.digest.md` 命名，`kp skeleton` 才对得上源文件夹里的 `.pptx` 和总页数。
- 文本看不出推导版式时，把幻灯片逐页导出成图通读：PowerPoint COM 的 `Slides(i).Export(path, "PNG", 1600, 900)`，输出到工作目录的 `slides/<章>/sNNN.png`，再拼成联页图（`slides/<章>_sheet/`，每张 2 行 × 2～3 页）翻看。只读源文件，不改课件。
- 每个课件单独 `DispatchEx("PowerPoint.Application")` 起实例，`Open(…, ReadOnly=True, WithWindow=False)`；导出完直接 `Quit()`，不要先 `Close()`——关掉最后一份演示后实例会自己退出。一次只导出一个课件。残留进程的清理见 §6。

## 2 B 段增量：用户附了模板卷（往年卷、样卷）

原则不变（exam-paper-word-edit 的 SKILL.md §2：模板只定卷面结构与命题框架，内容范围以课件为主，考点与模板错开）。落到操作上是四步：

1. **拆结构**：题型、题量、每题分值、各大题说明的原句、卷首版式（校名学期行 / 学院年级专业行 / 卷名 / 考生信息行 / 成绩表）逐项抄下来。题型题量分值写进 `requirements.types`（`count` / `each_marks` / `marks`，硬约束）；板块与难度比例，模板定死的照抄进 `requirements`，自己估的放 `targets`（软目标，脚本只报偏差）。卷首照原卷排进构建脚本。模板没写考试时长就自己定一个（按逐题 `estimated_minutes` 之和留出检查余量），交付说明里注明是假设。实跑：计算机卷逐题估算 101 分钟，时长定 120 分钟。
2. **量比例**：把模板卷每道题归到手头的板块上，算出各板块的分值比例，新卷按同一比例分配——比例照模板，考点换成源材料里有的。实跑：往年卷是 计算机基础 38 ∶ 通信与网络 62，新卷按题型分值取整成 39 ∶ 61（10+17+12 ∶ 48+13）。
3. **逐点对范围**：模板卷考过的每个考点三选一——源材料覆盖且是重点：换角度、换情境保留；源材料覆盖但不是重点：降为小分值或不考；源材料没覆盖：不保留分值，用同题型、同分值的源材料考点顶替。三处留痕：`kp.json` 的 `excluded`（没覆盖的，写明属于哪部分内容）、蓝图 `meta`（卷面来源与替换说明）、交付说明。实跑：计算机卷替换了令牌环、T1 载波、TCP/UDP、IP 地址与子网掩码、域名解析、CSMA/CD、幅移键控等；高数卷把模板的计算题 12（定积分，不在课件范围）换成间断点。
4. **不搬原题**：保留下来的考点也重写题干数据与情境。

`meta` 里除 `paper_title`（会成为考点清单、失分聚合里的卷名）外可以放自己的字段，`check_blueprint` 不报错。实跑写法：

```json
"meta": {
  "course": "计算机与网络基础",
  "paper_title": "计算机与网络基础 课程期末考试试卷（模拟卷）",
  "template": "北京外国语大学 2022—2023 学年第 1 学期《计算机与网络基础》课程期末考试试卷（A）",
  "scope": "五章思维导图（第一章 …、第五章 计算机网络概述）",
  "notes": ["结构照往年卷：单选 20×1、填空 10 空×1、名词解释 4×3、简述 6×5、计算 5 题（5+5+5+5+8）。",
            "往年卷中导图未覆盖的考点不保留分值：令牌环/令牌总线、T1 载波、TCP/UDP、IP 地址分类与子网掩码、域名解析、CSMA/CD、幅移键控 …；相应题位换为导图范围内的考点。",
            "板块分值：计算机基础（第一至三章）39 分、网络（第四、五章）61 分，与往年卷的 38∶62 基本一致。",
            "考试时长 120 分钟为假定值（往年卷未注明）；逐题估算作答时间约 101 分钟。",
            "考点层级依据导图自身的“核心/主线”表述和往年卷覆盖情况归纳，非任课教师提供。"]}
```

## 3 蓝图、验算、构建：三个脚本各管一件事

几十道题的蓝图有两千多行 JSON，手写必错。实跑里 B 段的文件分工：

| 文件 | 管什么 | 不管什么 |
|---|---|---|
| `tools/make_blueprint.py` | 生成 `blueprint.json`：题干、选项、解答、采分点、考点分值、作答空间写在同一处 | 排版 |
| `tools/verify.py` | 读生成好的蓝图，独立重算所有能算的答案，核对卷面一致性 | 排版、学科判断 |
| `build_paper.py` | 读蓝图出两卷 docx（用 `scripts/paper_kit.py`），把答题区的实际配置写回蓝图 | 改题目 |

**生成蓝图。** 题目用辅助函数拼，不手写 JSON：`mc(no, stem, options, answer, …)`、`fill(no, stem, blanks, …)`、`textq(no, qtype, marks, stem, steps, kp, rubric, …)`。评分单位由 `(K 号, 分值)` 列表生成，`kp_scores` 与 `topic_scores` 同时算出来（K 号 → 板块名的对应写在一个字典里）；作答空间由 `space()` 按手写行数生成。改一道题的考点或分值，板块合计自动跟着变。LaTeX 写在 Python 原始字符串里，转义交给 `json.dump`：

```python
S1, S2, S3, S4, S5 = "计算机系统概述", "信息与计算机", "操作系统", "数据通信基础", "计算机网络概述"
SEC = {}                                     # K 号 → 板块名，按章节成段填
for _k in ["K08", "K09", "K11", "K12", "K13"]:
    SEC[_k] = S1

def unit(uid, marks, diff, kp, rubric, aux=()):       # kp 如 [("K33", 1)] 或 [("K08", 3), ("K13", 2)]
    topic = {}
    for kid, v in dict(kp).items():
        topic[SEC[kid]] = topic.get(SEC[kid], 0) + v
    return {"id": uid, "marks": marks, "difficulty": diff, "topic_scores": topic,
            "kp_scores": dict(kp), "kp_aux": list(aux), "rubric": rubric}

def space(qid, basis, lines, reserve=1, line_h=10):
    return {"id": qid, "mode": "blank", "basis": basis, "width_mm": 170, "estimated_lines": lines,
            "line_height_mm": line_h, "reserve_lines": reserve, "allocated_height_mm": (lines + reserve) * line_h}
```

**独立验算。** `tools/verify.py` 从题面数据独立重算每个答案，再与蓝图里的解答逐步比对，任何一项 FAIL 都不出卷。实跑覆盖的检查：

- 计算题每一步：CRC 的模 2 除法逐行重算（解答里每一行 `被除数 ⊕ 除数 = 余数` 都对）、IEEE 754 用 `struct.pack(">f")` 取 32 位、香农 / 奈奎斯特 / 发送时延的数值；
- 选择题里能算的：进制转换、补码真值、ASCII 顺序、点阵字节数、比特率；
- 卷面一致性：单选答案字母分布（20 题 A/B/C/D 各 5）、四个选项互不相同、答案字母对应选项存在、填空题 `[[n]]` 个数 = 答案数 = 评分单位数；
- 高数卷另用 sympy 复核每道题的答案（环境没有 sympy 时改用数值代入等初等方法）。

**构建两卷。** `build_paper.py` 只写板块怎么排，字体、页码、公式、选项表、答题区都从 `paper_kit` 取；`kit.answer_block()` 的返回值写回蓝图对应题目的 `answer_spaces`。实跑用到的版式函数：`q_para`（题号悬挂缩进；题干里 `$…$` 是公式、`[[n]]` 是空位）、`render_steps`（解答步骤分文字段、居中公式段、居中正文段）、`render_rubric`（圈号采分点，整块同页）。

## 4 渲染、逐页核验、回填 `observed`

### 4.1 循环

```bash
python build_paper.py                                                    # 两卷 docx
python "<skill_dir>/scripts/docx_render.py" --outdir preview --dpi 110 试题卷.docx 答案与评分标准.docx
# 逐页看 preview/png/ 下两卷的每一页，把问题先列成清单再一起改；改完重新构建、渲染、整卷重看
python tools/measure_space.py                                            # 从 PNG 量答题区实际高度，回填 observed
python "<skill_dir>/skills/exam-paper-word-edit/scripts/answer_space.py blueprint.json --stage final --report space-final.json
python "<skill_dir>/skills/exam-paper-word-edit/scripts/check_blueprint.py blueprint.json --stage final --report final-check.json
```

- 实跑：计算机卷改了 3 轮才过。版面改动会改变后面的分页，每改一轮都要整卷重看，不能只看改过的页。
- 看的顺序：卷首信息行是否折行 → 每道题的括号、选项、空位是否被拆行 → 公式（空隙、分式大小、斜正体）→ 答案卷的答案表、解析、采分点是否与对应答案同页 → 页末有无孤立的标题或引导句。
- `docx_render.py` 输出里 `PDF …（N 页 · 引擎名）` 那行说明实际用了哪个渲染器；`提示 word-pywin32：…` 只是前一个引擎失败的原因，不是失败。引擎名是 `word-powershell` 而本机没装 Word 时，渲染其实由 WPS 完成（§6）。

### 4.2 公式（XSL 引擎：latex2mathml + MML2OMML.XSL）实测要点

这些只有渲染后才看得出来。修法统一做在构建脚本的公式入口处，题目文本不用手工迁就：

| 现象 | 修法 |
|---|---|
| `\,` `\;` `\quad` 和普通空格在 OMML 里全丢 | 只有 `~` 能留下（转成一个独立的不断行空格 run）。转换前把空隙都换成 `~` |
| `2W\log_{2}M` 排成 `2Wlog₂M`，`\log_{2}128` 的函数名与参数贴在一起 | 转换前自动补 `~`：变量 / 数字 / 右括号后面跟函数名、函数名（连上下标）后面跟参数。前面是另一个宏的结尾时（`\times\log`）不补 |
| 行内公式在运算符处折行：`… R = 1200 ×` 换行 `3 = 3600 bps` | 把句子缩短到公式能整段放在一行，或改成独立公式段 |
| 行内分式被压小；段落里一混入文字，公式就按行内尺寸排 | 分式一律放独立的公式段（`kit.para_math(doc, "$…$", align=CENTER)`），分值说明放题头 |
| 位串、长数字放进 `$…$` 后被排成公式体（字距、斜体） | 用正文段落排（居中的普通段落），或包在 `\text{…}` 里 |
| `\lim\limits` 的 lim 底部排成斜体 | 转换后给 `m:limLow` 里的 `m:r` 补 `m:sty val="p"` |
| 手工拼的方程组（`m:eqArr`）里的 run 没有字号，比正文小 | 给每个 `m:r` 补 `w:rPr`：Cambria Math + `w:sz` |

补空隙的规则如下，在 LaTeX → OMML 之前对公式文本做（`\text{…}` 里的内容先摘出去不处理）。判断"前面是不是另一个宏的结尾"要看前两个字符是否都是字母，只看紧邻的一个字符会一条都插不进去：

```python
_FUNC = r"\\[a-zA-Z]+(?:\^\{?\w+\}?|_\{?\w+\}?)*"   # 宏名（可带上下标），如 \cos、\log_{2}
_FN = r"\\(?:log|ln|lg|sin|cos|tan|cot|sec|csc|arcsin|arccos|arctan|sinh|cosh|tanh|exp|max|min|lim|det|gcd|deg)(?![a-zA-Z])"
_SCRIPTS = r"(?:\^\{?\w+\}?|_\{?\w+\}?)*"            # 函数名后的上下标

def _fix_plain(p):
    p = p.replace("\\\\ ", "\\\\")                    # cases 的换行符后不留空格（要先于 "\ " 的替换）
    p = p.replace("\\,", "~").replace("\\ ", "~")
    p = re.sub(_FUNC + r" +(?=[A-Za-z0-9\\])", lambda m: m.group(0).replace(" ", "~"), p)   # 宏后的空格 → ~
    p = re.sub(r"(?<![A-Za-z]{2})(?<=[A-Za-z0-9)\]}])" + _FN, r"~\g<0>", p)                 # 2W\log → 2W~\log
    p = re.sub(_FN + _SCRIPTS + r"(?=[A-Za-z0-9\\(])", lambda m: m.group(0) + "~", p)        # \log_{2}128 → \log_{2}~128
    return re.sub(r"(?<=[A-Za-z0-9})\]]) (?=[A-Za-z0-9\\(])", "~", p)                       # 普通空格 → ~
```

### 4.3 版面实测要点

| 现象 | 修法 |
|---|---|
| 卷首"学号 姓名 班级 考试日期"一行折行，"日"掉到下一行 | 版心 170 mm、正文 12 pt 时一行约 40 个全角字宽，空位宽度算进去别超。实跑：学号 4 + 姓名 4 + 班级 4 + 日期 3，年月日各 2 |
| 填空的下划线空位在行末被截掉一截，或把前后两个字拆到两行 | 空位用不断行空格（U+00A0，每个全角字宽 = 4 个）加下划线；全角空格是可断行点，不能用 |
| 单选题干刚好差一两个字，"（　　）。"单独占一行 | 缩短题干（如"某信道的波特率为"→"某信道波特率为"），让括号回到上一行 |
| 答案表 1.6 cm 的格子里"（10）"折成两行 | 题号格排纯数字 |
| "（3）发送时延："在页末，算式在下一页 | 以"："结尾的引导句设 `keep_with_next` |
| 采分点整块被甩到下一页，与参考答案分家 | 采分点标题和除末条外的各条都设 `keep_with_next`，参考答案的末段也挂进这条链 |
| 没有小问的题下面出现"第 1 小问 / 第 2 小问" | 一道题的多个评分单位（`units`）只是采分维度的切分时不标小问；题干里确有"（1）（2）"才标 |
| "（2 分）"在行末被拆成"（2"和"分）" | 数字与"分"之间用 U+00A0 |
| 圈号 ①②③ 缺字或字体不一致 | 圈号所在的 run 显式用宋体（Times New Roman 没有这些字形） |
| 解析里出现"16imes16" | `"$16\times16$"` 不是原始字符串，`\t` 成了制表符。含 LaTeX 的 Python 字符串一律用原始字符串，生成蓝图后扫一遍控制字符 |

### 4.4 `observed` 怎么量

`answer_space.py --stage final` 要求每处答题区有页面观测，数字必须来自渲染结果，不能照抄配置值（见 exam-paper-word-edit 的 answer-space-components.md）。实跑脚本 `tools/measure_space.py`（约 90 行，用到 `pdftotext` 与 Pillow）：

1. `pdftotext -bbox 试题卷.pdf -` 取每个词的页码与坐标（pt）；没有 poppler 时用 PyMuPDF 的 `page.get_text("words")`。版心底 = 841.9 − 56.7 pt；110 dpi 下 1 px = 72/110 pt。
2. 逐页读 PNG，把有墨迹的行并成"墨迹段"（连续行为一段）。
3. 定位题号：各大题题号都从 1 起时，先按 x < 70 pt 且以"三、/四、/五、"开头的词定板块，再在板块内按"`n．`"开头、x ≈ 56.6 pt 的词定小题。题号所在墨迹段起、白隙 ≤ 14 px 的相连几段是题干（含续行）。
4. 题干末行到下一个墨迹段（或版心底）之间的空白就是答题区，分三种情况：
   - 页中题：高度 =（下一题首行墨迹 − 题干末行墨迹）− 题干段后距 − 下题段前距（实跑 2 pt + 6 pt）。含约 1 mm 的行盒余量，偏乐观。
   - 页末题：高度取配置值，但校验（版心底 − 题干末行墨迹）− 段后距 ≥ 配置值。
   - 题干后紧跟大题头：同页末题处理，段前距换成大题头的（实跑 12 pt）。
5. 写回 `observed = {height_mm, width_mm, writing_lines, drawing_height_mm: 0, page_segments, method}`，`writing_lines = height_mm // line_height_mm`；实测比配置值少 1.5 mm 以上就报错退出。

实跑：页中题的实测空白比配置值多约 3 mm（表格单元格内边距），15 处全部达标。

## 5 交付与收尾

```bash
python "<skill_dir>/scripts/exam_prepare.py" kp export --work "<工作目录>"     # → paper_kp.json
python "<skill_dir>/scripts/exam_prepare.py" kp xlsx   --work "<工作目录>"     # → 考点清单.xlsx
python "<skill_dir>/scripts/exam_prepare.py" status   --work "<工作目录>"     # B 段"完成"后再交付
python "<skill_dir>/scripts/exam_prepare.py" deliver paper --work "<工作目录>"
```

- 交付后用 `sha256sum` 把交付目录里的 5 个文件和工作目录里的成品对一遍（PDF 在 `preview/`），并确认源文件夹里只多了一个交付目录。
- 只出卷时 `status` 的"下一步"仍会提示 `deliver marking`，忽略。
- 交付说明写清：结构与分值、各板块分值与难度分布、考试时长（是假设的要说明）、与模板卷的偏差（哪些考点被替换）、做了哪些核验（独立验算、蓝图检查、答题区实测、逐页核验及其所用渲染器）、没做的（批改、督学）、层级是归纳而非教师给定、未考考点在哪里看（考点清单.xlsx）。

## 6 宿主与环境要点（实跑：Windows 10 · Python 3.14 · WPS 12.1）

- **WPS 顶替 Word**：本机没装 MS Word 时，`Word.Application` 这个 COM ProgID 由 WPS 注册，`docx_render.py` 的 `word-powershell` 引擎照样出 PDF 和 PNG，但 PDF 的制作者是"WPS 文字"，排版按 WPS 的规则。交付说明里写明"页面核验用的是 WPS 渲染，不是 MS Word"，用 Word 打开后版面可能略有出入。
- **残留进程**：每次渲染留下一对无窗口的 `wps.exe`（`/Automation -Embedding` 的父进程 + `/wps /from_prome …` 的子进程，命令行都含 `/Automation`），实跑一场会话累计清理 26 个；幻灯片导出留下的是 `wpp.exe`。渲染结束后按命令行清理，不要按进程名全杀——用户自己开的 WPS 是 `Run -Entry=EntryPoint` 的主进程加一个 `cefhomepage` 子进程，不带 `/Automation`：

  ```powershell
  Get-CimInstance Win32_Process -Filter "Name='wps.exe' or Name='wpp.exe' or Name='et.exe'" |
    Where-Object { $_.CommandLine -match '/Automation' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
  ```

- **工作目录被挪走**：用户会在会话中途整理目录。Bash 报 `spawn …bash.exe ENOENT` 不是环境坏了，是会话的当前目录已经不存在；每条命令都以 `cd <仍存在的绝对路径> &&` 开头，去新位置找旧文件，不要重建旧目录。
- **正则别走 heredoc**：经 Bash 工具的 `python - <<'EOF'` 跑含反斜杠的正则会被转义搅乱（报 unbalanced parenthesis 或结果不对），写成脚本文件再跑。
- **`cut -c` 会截断中文**：Git Bash 的 `cut -c` 按字节截断，切在多字节字符中间会让整段输出乱码；看中文文件用读文件工具或 Python。

## 7 实跑记录（2026-12-19）

| | 高等数学（上）期末模拟卷 | 计算机与网络基础期末模拟卷 |
|---|---|---|
| 源材料 | 5 个 PPTX（71 / 153 / 198 / 119 / 187 页）+ 往年卷 PDF | 5 张思维导图（原课件 95 / 130 / 62 / 58 / 168 页）+ 往年卷 PDF |
| 台账 | 59 个考点（高频 24 / 重点 18 / 常规 17） | 100 个考点（高频 24 / 重点 25 / 常规 51） |
| 卷面 | 计算题 12×5、解答题 3×6、证明题 2×6、综合题 10 | 单选 20×1、填空 10×1、名词解释 4×3、简述 6×5、计算 4×5+8 |
| 独立验算 | sympy 复核每题答案 | 58 项检查全部通过 |
| 页数（试题卷 / 答案卷） | 8 / 11 | 8 / 10 |
| 逐页核验 | WPS 渲染 | WPS 渲染，版面修正 3 轮 |

两卷都已交付到各自源文件夹下的交付目录。工作目录在技能仓库之外，里面的 `tools/` 与 `build_paper.py` 可作参考实现，不随技能分发。
