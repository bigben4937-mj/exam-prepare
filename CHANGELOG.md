# Changelog

## 1.2.0

- 新增基础卷与提高卷的独立蓝图、Word 构建、考点映射和成套交付。双卷共用同一份课程台账，可按卷别继续批改。
- `doctor` 增加双卷试组与失败用例，原单卷命令继续可用。

## 1.1.0 - 2026-12-12

A 段子技能置换：`skills/powerfocus` v1.0.0（判型→页地图→关键页）替换为 `skills/powerfocus_example` v0.1.0
（全文精读 → ★ 分级 → 知识导图）。工作方式从"挑 20% 关键页"变为"提取全文、通读后手写考点摘要"，
链路与文档同步调整，其余子技能与依赖打包不变。

### 变化：A 段工作流

- `deck` 重做：`.pptx/.pptm/.ppsx` 用子技能的标准库提取（首行 `TOTAL_SLIDES=N`、逐页 `===== SLIDE N =====` 标记）；
  老版 `.ppt` 走子技能的二进制文本原子扫描并自动过滤母版占位噪声——没有页边界，页数未知，诚实降级不报错。
  由脚本落盘 `courseware/<课件名>.txt`，不依赖 shell 重定向。去掉 v1.0.0 的 `--pages/--no-map` 判型参数。
- A 段交接物从 `points.md` 改为 **考点摘要 `<课件名>.digest.md`**（手写）：`## 小节` 分组，每条 `★? 关键词：属性 [pN]`；
  **★ 只照抄课件自己的分级**（教学重点/能力要求/本章小结），`[pN]` 取自提取文本的 SLIDE 标记，支持 `p5` / `p8-9` / `p5, p8`。
- `kp skeleton --digest`：解析 digest 生成台账骨架，页码直接来自 `[pN]`，页数用提取文本的 TOTAL_SLIDES 校验；
  ★ 预判为"重点"，其余为"常规"（高频仍由整理时定）。有 deck 引用但无页码的考点会提示 warning（督学建议指不到课件页）。
- A 段可选知识导图改为按子技能 Step 4 填 spec 渲染，PNG 放进 courseware/。

### 变化：D 段薄弱导图

- `kp weakmap` 重写：不再需要课件文件本体。从 `kp_stats.json` 按**考点状态逐条拆分**——薄弱 → 右侧玫红 ★ 分支，
  已掌握与待巩固 → 左侧灰蓝分支，生成 spec JSON 后经新增 `scripts/render_map.py`（封装子技能的 mm_engine）渲染 PNG。
- `ep_core.pillow_python()`：按 当前解释器 → zcode-python → py/python3/python 顺序探测带 Pillow 的解释器；
  都没有时只交付文字建议并说明（doctor 里该组为 DEGRADED）。

### 子技能的改动（powerfocus_example）

- 除 v1.0.0 已有的三类改动外，对 `mm_engine.py` 加两处最小补丁：中文字体按平台回退（原版写死 Windows 微软雅黑路径，
  可用环境变量 `EP_MINDMAP_FONT` / `EP_MINDMAP_FONT_BOLD` 指定）；目标路径打不开时先建目录重试、再落系统临时目录
  （原版写死回退到无关项目目录）。SKILL.md 加链路横幅，其余原样。

### 变化：doctor 与夹具

- A 组自检改为真实跑 `deck`（夹具课件校验 txt 落盘、TOTAL_SLIDES、末页标记）与测试导图渲染（无 Pillow 时 DEGRADED，
  有则切带 Pillow 的解释器渲染验证）。链路组的骨架检查名改"考点台账骨架（digest → K 号 + 课件页）"，
  补丁用例按新夹具重写。夹具 `points.md` 换成 `示例_数制与编码_教学课件.digest.md`，`expected.json` 的 deck 只留 `{"pages": 9}`。

### 验证记录（Windows 10 · Python 3.14）

- `doctor` 完整自检 4/4 组通过，约 15 秒；系统 Python 无 Pillow 时 A 组自动切 zcode-python 渲染通过（降级路径实测有效）。
- 95 页真实课件全文提取 716 行、TOTAL_SLIDES=95；digest → skeleton → show 产出 7 考点带真实页码。
- 老版 `.ppt`（二进制）提取 309 行、母版占位噪声 0 行、页数未知提示正确。
- 五段命令行走查 init → deck → digest → skeleton → apply → B → C → D → weakmap → deliver 共 13 步全部通过，
  含新增中间态"课件全文已提取 N 份，尚未写考点摘要（digest）"。
- 薄弱导图 PNG 两轮视觉 QA：按考点状态拆分分支后，左右两侧各 2 叶、图例与语义一致、无缺字。

## 1.0.0 - 2026-12-11

首个版本。把 powerfocus v1.0.0、exam-paper-word-edit v0.5.0、paper-marker v0.1.0 封装成一个全流程技能 exam-prepare，
建立"课件 → 考点 → 试卷 → 阅卷 → 督学建议"的全链路衔接，并补上三者所需的全部随包依赖。

### 新增：全链路衔接

- 考点台账 `kp.json`：考点带 K 号、板块、层级（高频/重点/常规）和课件页码。K 号在五个阶段里不变，
  是考点清单、批改计划、督学建议互相对齐的依据。
- `kp skeleton`：从 powerfocus 的要点文件自动生成台账骨架，考点自动带上 K 号与课件页；
  `kp apply` 用一个补丁批量整理（板块改名与拆分、层级、合并、增删、确认）。
- 蓝图新增可选字段 `units[].kp_scores / kp_aux` 与题目 `no`：`kp export` 逐项核对考点口径、板块口径与采分点口径一致，
  生成 `paper_kp.json`（题号 ↔ 考点 ↔ 分值）。
- `kp xlsx`：从最终蓝图反算，生成真实 Excel 考点清单（考点清单 / 题目索引 / 板块汇总三个工作表），
  分值合计等于总分，高频、重点有显式标记。
- `kp stats`：逐考点失分聚合。一题跨多个考点时可用 `kp_got` 写明各考点得分，不写则按分值估摊并标注；
  支持多份学生卷。同时印出逐题得分表与考点得分率表，直接写进批改报告。
- `kp next`：生成下一轮命题重点 `next_focus.json`（加强 / 巩固 / 保持 / 本轮未考），闭环到下一次命题。
- `kp weakmap`：把薄弱考点标回课件思维导图（失分考点红色）。
- `status`：逐段核对交接物，印出每段状态与下一步；`init` 建工作目录；`deliver` 在源文件夹下新建交付目录，不覆盖、不动其他文件。
- `deck`：封装 A 段的判型、页地图与 focus 落盘，不依赖 shell 重定向。

### 新增：运行前检查

- `doctor`：用随包夹具把每个子技能真实跑一遍（powerfocus 的 type/outline/focus/build/导图，exam-paper-word-edit 的
  蓝图与作答空间核对、Word 组件、公式，paper-marker 的抽卷、红色回写与批注、PDF 与 PNG 渲染，以及全部链路胶水），
  末尾印出依赖、分工与结论；`--fix` 用随包 wheels/ 离线安装缺失依赖；`--quick` 跳过导图与渲染。

### 新增：随包依赖与出卷工具

- `vendor/`：python-docx、openpyxl、latex2mathml、typing_extensions、et_xmlfile 的源码，环境未安装时脚本自动回退，免安装。
- `wheels/`：上述包与 lxml、pywin32、Pillow 的 wheel（Windows x64 · Python 3.14），供 `doctor --fix` 离线安装。
- `requirements.txt`：同一批依赖的版本清单，供其他平台或 Python 版本联网安装。
- `paper_kit.py`：出卷排版工具箱（A4 卷面、中西文字体、页码域、选项表、答题区）与 LaTeX → Word 原生公式，
  双引擎：Office 的 MML2OMML.XSL（含分段函数 cases）优先，pandoc 兜底。
- `docx_render.py`：docx → PDF → 逐页 PNG。渲染依次尝试 Word（pywin32、PowerShell COM）与 LibreOffice，
  转图依次尝试 PyMuPDF、pdftoppm、pypdfium2。
- `jsonfix.py`：诊断并修复蓝图 JSON 里的 LaTeX 反斜杠问题（非法转义补全、被吃掉的 `\frac` `\alpha` 等命令还原）。

### 子技能的改动

- 规则与逻辑原样保留。脚本补丁：`word_components.py`、`mark_paper.py`、`extract_doc.py` 缺 python-docx 时回退到
  随包 vendor/；`check_blueprint.py`、`answer_space.py`、`mark_paper.py`、`extract_doc.py`、`render_doc.py` 统一 UTF-8 输出。
- 三份子技能 SKILL.md 开头加"在 exam-prepare 里使用"的链路横幅；正文未改。
- 督学建议独立为 D 段成品：全链路模式下批改报告只陈述事实（逐题得分、错题清单、考点得分率），学习建议写进督学建议.md。

### 验证记录（Windows 10 · Python 3.14）

- `doctor` 完整自检 4/4 组通过，约 4 秒，临时目录自动清理。
- 全新空虚拟环境：直接运行时 A 段与链路组靠随包 vendor/ 通过，B、C 组准确报出缺 lxml；`doctor --fix` 不联网装好后 4/4 通过。
- 命令行走查 init → A → B → C → D → deliver 共 13 步，`status` 的状态推进与下一步提示全部符合预期。
- 95 页真实课件：页地图、导图（94 个叶子，uncovered 0）、台账骨架（考点带真实页码并回指源文件夹）均正常。
