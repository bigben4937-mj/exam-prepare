# 全链路作业手册

本文只写"五段怎么接起来"。每段的学科规则在对应子技能的 SKILL.md 里，数据格式在 [chain-format.md](chain-format.md)。
`<skill_dir>` 指本技能目录，`<工作目录>` 指 `init` 建的目录，命令都写成 `python "<skill_dir>/scripts/exam_prepare.py" …`（下文简写为 `exam_prepare.py`）。

> 增量：源不是 PPT（思维导图、公式很多的课件）、附了模板卷、渲染核验与宿主问题的实测做法，集中在 [mindmap-and-template.md](mindmap-and-template.md)，索引见 §9。

## 0 工作目录总览

```
<工作目录>/
├─ chain.json            init 生成：考试名、入口、源文件夹、交付记录
├─ courseware/           A 段：<课件名>.txt（全文提取）· <课件名>.digest.md（考点摘要）· 思维导图 PNG
├─ kp.json               A → B：考点台账（K 号、板块、层级、课件页）
├─ blueprint.json        B 段工作记录：题目全文、解答、采分点、考点分值、作答空间
├─ build_paper.py        B 段构建脚本（你写的，用 scripts/paper_kit.py）
├─ 试题卷.docx  答案与评分标准.docx  考点清单.xlsx     B 段成品（文件名要含"试题卷""答案""考点清单"，deliver 靠它找）
├─ paper_kp.json         B → C：题号 ↔ 考点 ↔ 分值（kp export 生成）
├─ preview/              渲染出的 PDF 与逐页 PNG
├─ extract.json  marking.json                        C 段：抽卷结果、批改计划
├─ <学生>-批改.docx  批改报告.md                      C 段成品（文件名要含"批改""批改报告"）
├─ kp_stats.json         C → D：逐考点失分聚合（kp stats 生成）
├─ 督学建议.md  next_focus.json  weakmap/            D 段成品
```

所有中间产物都写在这里，不写进源文件夹。`status` 按上面的文件名找交接物，名字别另起。

## 1 A 段：课件 → 考点

目标：一份整理好的 `kp.json`——每个考点有 K 号、所属板块、层级、**来自哪个课件的哪几页**。

**每个课件按 powerfocus_example 的流水线做**（精读规则、★ 分级、导图规划见 `skills/powerfocus_example/SKILL.md`，本文不重复）：

```bash
python "<skill_dir>/scripts/exam_prepare.py" deck --work "<工作目录>" --deck "<课件>"    # 全文提取，存 courseware/<课件名>.txt
# 用文件工具通读 <课件名>.txt（先看 教学重点/能力要求/本章小结 页），写考点摘要 courseware/<课件名>.digest.md
# 需要知识导图时：按该子技能 Step 4 复制 mindmap_template.py 填 SPECS，out 指到 courseware/，运行渲染
```

- `deck` 由脚本落盘，不用 shell 重定向（Windows PowerShell 的 `>` 会存成 UTF-16/GBK）。`.pptx/.pptm/.ppsx` 走标准库提取（首行 `TOTAL_SLIDES=N`，逐页 `===== SLIDE N =====` 标记）；老版 `.ppt` 走二进制文本原子扫描并自动过滤母版占位噪声——没有页边界，页数未知，digest 每条**不带 `[pN]`**，督学建议改按小节指路。
- **考点摘要必须叫 `<课件名>.digest.md`**（课件名不含扩展名）：`kp skeleton` 靠它对上课件文件与总页数，页码才校验得了。格式见 [chain-format.md](chain-format.md)：`## 小节` 分组，每条 `- ★? 关键词：属性 [pN]`。
- **★ 只照抄课件自己的分级**（教学重点 / 能力要求 / 本章小结 里的 掌握/熟悉/了解），不按自己的判断排名级——骨架把 ★ 预判为"重点"；`[pN]` 取自提取文本的 SLIDE 标记，不要凭印象填。
- 多个课件各自做一遍，全部放进同一个 `courseware/`。

**全部课件做完后生成并整理台账：**

```bash
python "<skill_dir>/scripts/exam_prepare.py" kp skeleton --work "<工作目录>"    # 每个 digest 的叶子 → 一个考点（草稿）
python "<skill_dir>/scripts/exam_prepare.py" kp show --work "<工作目录>"          # 表格形式看一遍
# 写补丁 patch.json（格式见 chain-format.md §2），然后：
python "<skill_dir>/scripts/exam_prepare.py" kp apply --work "<工作目录>" patch.json
python "<skill_dir>/scripts/exam_prepare.py" status --work "<工作目录>"
```

骨架只是起点，整理才是 A 段的核心工作：

- **板块**：骨架默认一个课件一个板块。板块要对应命题时的 `allowed_topics`——按章节或按知识主题都行，但要能承载分值分配；用补丁改名、拆分、合并。
- **考点**：把叶子归纳成"能出一道题、能判对错"的粒度。合并重复的，删掉不考的（说明写进 `excluded`），补上精读时漏掉的重点。
- **层级**（三选一）：
  - `高频`——课件反复强调、例题习题密集，或模板卷/往年卷常考、用户点名必考；
  - `重点`——课件自己的 教学重点/能力要求 页列为掌握（digest 里带 ★）、小结页强调；
  - `常规`——其余在考查范围内的内容。
  - 每个考点写一句 `evidence`（为什么这么定）。依据只来自手头的课件、模板和用户要求，不编造"官方考频"。
- **课件页**必须来自 digest 的 `[pN]`，不要凭印象填；`status` 会核对是否超出课件页数（`.ppt` 课件页数未知，`status` 会提示）。
- 有模板卷时，沿用 exam-paper-word-edit 的分工：模板定结构与框架，内容范围以课件为主，考点与模板错开；模板考过而课件未覆盖的点不保留分值。

门槛：`status` 的 A 段显示"完成"——无错误、草稿为 0。

## 2 B 段：考点 → 试卷

组基础卷与提高卷时，转到[双卷工作流](paired-papers.md)。以下蓝图字段、渲染和考点核对方法对每一卷分别适用。

按 `skills/exam-paper-word-edit/SKILL.md` 的 1—6 节做（归整输入、分配分值、逐题方案、出题与采分点、生成 Word、验证交付）。下面只写链路上新增的部分。

**蓝图里加考点口径。** 在原有结构上每个评分单位（`units[]`）多两个字段：

```json
{"id": "4(1)", "marks": 4, "difficulty": "中", "topic_scores": {"数据通信": 4},
 "kp_scores": {"K21": 3, "K07": 1}, "kp_aux": ["K09"],
 "rubric": [{"criterion": "…", "marks": 2}, {"criterion": "…", "marks": 2}]}
```

- `kp_scores` 的 K 号必须来自 `kp.json`，合计等于该单位分值；同一板块下所有考点分值之和要等于 `topic_scores` 里该板块的值。`kp export` 会逐项核对，`kp xlsx` 出的清单分值口径因此与答案卷采分点一致。
- `allowed_topics` 用 `kp.json` 里的板块名，一字不差。
- 卷面题号与蓝图 `id` 不一致时（如各大题内重新编号），给题目加 `"no": "二、3"`；这个 `no` 就是考点清单、批改计划、督学建议共用的题号。
- 分配分值时先看层级：高频、重点考点优先给足分值；`kp.json` 里没有挂任何分值的考点会出现在"未考考点"里，留给下一轮。

**生成两卷。** 用 `scripts/paper_kit.py`（A4 卷面、字体、页码域、选项表、答题区、LaTeX→Word 原生公式），构建脚本只写"板块怎么排"：

```python
import sys; sys.path.insert(0, r"<skill_dir>/scripts")
import paper_kit as kit
doc = kit.setup_doc(); kit.add_footer(doc); kit.header_block(doc, "×× 期末试卷")
kit.section_header(doc, "一、选择题", "（每小题 3 分）")
p = kit.numbered(doc, 1, "题干，公式写成 $x^2+\\frac{1}{2}$")
kit.add_math_choices(doc, ["$1$", "$2$", "$3$", "$4$"], columns=2, stem_p=p)
kit.answer_block(doc, q["answer_spaces"])          # 返回实际配置，回填进蓝图的 width_mm / allocated_height_mm
kit.keep_component_tables_together(doc); kit.save(doc, "试题卷.docx")
```

文本里用 `$...$` 包住 LaTeX（分段函数 `cases` 也支持）。JSON 里的 LaTeX 反斜杠要双写；文件用文件工具写，不要用 heredoc。蓝图读不了或公式乱了，先跑 `python "<skill_dir>/scripts/jsonfix.py" blueprint.json` 诊断。

**核验与交接。**

```bash
python "<skill_dir>/skills/exam-paper-word-edit/scripts/check_blueprint.py blueprint.json --stage final --report final-check.json
python "<skill_dir>/skills/exam-paper-word-edit/scripts/answer_space.py  blueprint.json --stage final --report space-final.json
python "<skill_dir>/scripts/docx_render.py 试题卷.docx 答案与评分标准.docx --outdir preview      # docx → PDF → 逐页 PNG
python "<skill_dir>/scripts/exam_prepare.py" kp export --work "<工作目录>"     # → paper_kp.json
python "<skill_dir>/scripts/exam_prepare.py" kp xlsx   --work "<工作目录>"     # → 考点清单.xlsx（考点清单 / 题目索引 / 板块汇总）
python "<skill_dir>/scripts/exam_prepare.py" status  --work "<工作目录>"
```

- `docx_render.py` 依次尝试 Word（pywin32、PowerShell）和 LibreOffice，并把 PDF 转成 `preview/png/` 下的逐页图。**逐页看完所有图**再交付；没有渲染器时保留 docx，并在交付时说明"未完成页面核验"。
- 页面检查后把实际可写容量记回蓝图的 `answer_spaces[].observed`，`answer_space --stage final` 才能通过。
- 门槛：`status` 的 B 段显示"完成"（蓝图 final、作答空间、考点口径、三份成品、`paper_kp.json` 齐备）。

## 3 C 段：试卷 → 阅卷

按 `skills/paper-marker/SKILL.md` 做（抽卷、逐题判分、写批改计划、回写、核验、报告）。链路上的约定：

- `marking.json` 的 `questions[].no` 用 `paper_kp.json` 里的题号；`kp` 填 **K 号**（写考点名也能对上，但 K 号最稳）。
- 一题跨多个考点、学生各考点得分不同（例如 6 分的题，CRC 部分 4 分全对、检错码部分 2 分全错）时写 `"kp_got": {"K21": 4, "K22": 0}`；合计必须等于该题得分。不写时：单考点题整题得分归它，多考点题按分值比例估摊并在表里标注"估摊"。
- 判对的小题照旧只写 `no/anchor/full/got/verdict`。
- 多个学生：每人一个 `marking/<学生>/marking.json`，批改卷命名 `<学生>-批改.docx`。

```bash
python "<skill_dir>/skills/paper-marker/scripts/extract_doc.py 学生卷.docx --out extract.json
# 判分 → 写 marking.json
python "<skill_dir>/skills/paper-marker/scripts/mark_paper.py --paper 学生卷.docx --plan marking.json --out "<学生>-批改.docx"
python "<skill_dir>/scripts/docx_render.py "<学生>-批改.docx" --outdir preview        # 核对红字、批注、徽标落点
python "<skill_dir>/scripts/exam_prepare.py" kp stats --work "<工作目录>"              # → kp_stats.json，并印出两张表
python "<skill_dir>/scripts/exam_prepare.py" status --work "<工作目录>"
```

**批改报告.md**（单个学生）：卷面信息与判分说明（假设、存疑项）→ `kp stats` 印出的**逐题得分表** → 错题清单（按错因归类）→ `kp stats` 印出的**考点得分率表**。学习建议不在这里展开，写一句"见督学建议.md"。多个学生时另加各卷总分表与共性错因。

门槛：`status` 的 C 段显示"完成"。

## 4 D 段：阅卷 → 督学建议

输入只有 `kp_stats.json`（分数事实）和 `kp.json`（课件页）。先看清聚合结果，再写建议：

```bash
python "<skill_dir>/scripts/exam_prepare.py" kp stats --work "<工作目录>"     # 没跑过或 marking.json 改过就重跑
python "<skill_dir>/scripts/exam_prepare.py" kp next   --work "<工作目录>"     # → next_focus.json：下一轮命题重点
python "<skill_dir>/scripts/exam_prepare.py" kp weakmap --work "<工作目录>"    # 可选：薄弱考点导图（失分考点玫红高亮；需要 Pillow）
```

**督学建议.md 的结构**（写给 学生/家长/老师 看，具体到本卷，不写套话）：

1. **学情概览**：总分、得分率、薄弱/待巩固/保持各几个；若是班级卷，写平均分、最高最低与共性薄弱。
2. **薄弱考点（优先处理）**：按 `kp stats` 的顺序逐条写——
   - 考点名与得分率、丢了哪几道题的分；
   - 错因（来自批改记录，一两句）；
   - **回到课件**：`kp.json` 里记的课件与页码，写明"看什么"（哪个定义、哪道例题、哪张小结）；
   - 要做的事：重做本卷第几题，再练什么类型的题、大约几道。
   - 高频、重点层级且薄弱的排最前；估摊得来的得分率，说明是近似。
3. **复习顺序与安排**：先概念性错误、后计算失误；给一个可执行的顺序（例如"先 K07 → 再 K12 → 每天 20 分钟"）。
4. **保持项**：已掌握的考点一句话带过，说明维持常规练习即可。
5. **下一轮命题建议**：读 `next_focus.json`——哪些要加强或换角度再考、哪些保持、本轮未考的考点；只给方向，具体分值由下一轮蓝图定。
6. 若生成了薄弱导图，用 `![薄弱考点分布](路径)` 嵌入。

门槛：`status` 四段全部显示"完成"。

## 5 交付

```bash
python "<skill_dir>/scripts/exam_prepare.py" deliver paper   --work "<工作目录>"
python "<skill_dir>/scripts/exam_prepare.py" deliver marking --work "<工作目录>"
```

- 在**源文件夹**下新建 `试卷_<考试名>_YYYYMMDD`（试题卷、答案卷、考点清单.xlsx，有 PDF 一并放入）与 `批改_<考试名>_YYYYMMDD`（批改卷、批改报告、督学建议、薄弱导图）。同名目录已存在时追加 `-2`、`-3`；已有同名文件不覆盖。
- 只放成品。蓝图、批改计划、预览图、构建脚本留在工作目录。
- 源文件夹在 `init` 时没指定，就在命令里加 `--source "<文件夹>"`。
- 只出卷就只跑 `deliver paper`。交付时用几句话说明：分值怎么分配、预计难度、重要偏差、哪些核验没做。

## 6 闭环：下一轮

下一轮出卷时：新建工作目录（`--entry paper` 或 `full`），把上一轮的 `kp.json` 复制过去（课件没变就不用重做 A 段），读上一轮的 `next_focus.json`——加强项提高分值或换角度，保持项维持覆盖，未考考点补上。考完再批改，`kp stats` 就能和上一轮按 K 号对比。

## 7 部分入口

- **只出卷、没有课件**：跳过 A 段，在写蓝图的同时手写一份 `kp.json`（`source` 填 `declared`，没有 `decks`，考点不带页码），其余相同。
- **只批改**：`init --entry marking`。有本技能出的考点清单时，`kp` 尽量用当时的 K 号；没有台账也能做——`kp stats` 按批改计划里的考点名聚合（归入"未关联台账"），督学建议就无法指向课件页，改用答案卷里的解析与错题来指路，并在建议里说明。
- **只提炼考点**：做到 A 段完成即可，交付导图；`kp.json` 留给以后出卷用。

## 8 宿主要点

- 包内所有脚本统一 UTF-8 输出。Windows 上把它们和其他会输出中文的命令放在同一条 shell 调用里时，给整条命令加 `PYTHONIOENCODING=utf-8`，避免混排乱码。
- Bash heredoc 会吃反斜杠：含 LaTeX 的脚本、JSON、要点文件一律用文件工具写。`python -I` 会忽略 `PYTHON*` 环境变量，本技能的脚本不需要 `-I`。
- 渲染时脚本自己起一个 Word 实例并退出，不要同时在该文件上开着 Word。
- macOS 用 `python3`，路径含空格要加引号；思维导图渲染需要 Pillow 与中文字体（微软雅黑 / 苹黑），`kp weakmap` 找不到带 Pillow 的解释器时只交付文字建议并说明。

## 9 增量：源不是 PPT、有模板卷、渲染核验

以下三种情况在原手册之上有实测做法，全文见 [mindmap-and-template.md](mindmap-and-template.md)：

- **源是思维导图（PNG / markmap HTML），或公式很多、文本提取会丢公式的 PPT**（该文 §1）：导图不跑 `deck`，切块放大读图后照常写 digest；`kp skeleton` 给出的 deck 没有文件名和页数，用补丁的 `decks` 补上。★ 只给导图自己标了"核心 / 主线"的条目，骨架带入的 evidence 要逐条重写。公式多的 PPT 另抽公式文本，并把幻灯片导出成图通读。
- **用户附了模板卷（往年卷、样卷）**（该文 §2）：结构照模板；把模板卷逐题归到手头的板块上量出分值比例，新卷按同一比例分配；模板考过而源材料没覆盖的考点不保留分值，用同题型的源材料考点顶替，并在 `kp.json` 的 `excluded`、蓝图 `meta` 和交付说明里留痕。
- **构建 → 渲染 → 核验 → 回填 `observed`**（该文 §3～§4）：蓝图用脚本生成，另写脚本独立验算，构建脚本只管排版；XSL 公式引擎丢空隙、行内公式折行、下划线空位被截断、采分点跨页等版面问题的修法，以及从渲染图量答题区高度的方法。
- **宿主**（该文 §5～§6）：没装 Word 时 WPS 顶替 COM 渲染，交付说明要写明；每次渲染留下一对带 `/Automation` 的 `wps.exe`，按命令行清理；工作目录被挪走会让 Bash 报 ENOENT。
