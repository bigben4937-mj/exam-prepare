# 交接物格式

五段之间靠文件衔接，格式如下。带 ★ 的是你要手写的，其余由脚本生成、你只读。
JSON 交接物都是 UTF-8；考点摘要（digest）是 UTF-8 的 Markdown。完整样例见 `checks/fixtures/chain/`（kp.json、blueprint.json、marking.json）与 `checks/fixtures/courseware/`（digest）。

## ★ `<课件名>.digest.md` — 考点摘要（A 段手写，A → 台账的交接物）

每个课件一份，放在 `courseware/`，**文件名必须叫 `<课件名>.digest.md`**（课件名不含扩展名）——`kp skeleton` 靠它对上课件文件与提取出的总页数。每条叶子都会成为一个候选考点（草稿），页码直接来自 `[pN]`：

```markdown
**示例_数制与编码_教学课件** — 数制与编码和冯·诺依曼体系结构 `共 9 页 · 依据 .pptx 全文提取整理`

## 一、数制与编码
- ★ 基数：进位计数制中所用数码的个数 [p5]
- ★ 位权：数码所在位置对应的权值，如 (1011)₂ 中最高位为 2³ [p5]
- ★ 二进制与十六进制的转换：以小数点为界每 4 位一组 [p6]

## 二、计算机系统结构
- ★ 冯·诺依曼体系结构：运算器、控制器、存储器、输入设备、输出设备 [p8]
- 程序存储与程序控制：采用二进制表示数据和指令 [p8]
```

- `## 小节标题` 分组（成为考点的 `topic`，督学建议里用来指路）；首行的一句话主旨与页数说明不进台账。
- 每条 `- ★? 关键词：属性 [pN]`：关键词 ≤ 24 字；**★ 只照抄课件自己的分级**（教学重点/能力要求/本章小结 里的 掌握/熟悉/了解），骨架把 ★ 预判为"重点"；`[pN]` 取自 `deck` 提取文本的 `===== SLIDE N =====` 标记，支持 `[p5]` `[p8-9]` `[p5, p8]`。
- 老版 `.ppt` 提取没有页边界：digest 不带 `[pN]`，骨架不记该课件的页码（`status` 会提示页数未知）。

## ★ kp.json — 考点台账（A 段产出）

`kp skeleton` 先生成骨架，你用补丁整理。一个考点 = 能出一道题、能判对错的粒度。

```json
{
  "schema": "exam-prepare/kp@1",
  "exam": "计算机与网络基础 期末考试（A卷）",
  "source": "courseware",
  "decks": [
    {"id": "D1", "file": "第一章 计算机系统概述.pptx", "path": "D:/课件/第一章 计算机系统概述.pptx", "pages": 95}
  ],
  "sections": [
    {"id": "S1", "name": "计算机系统"},
    {"id": "S2", "name": "数据通信"}
  ],
  "points": [
    {"id": "K01", "name": "冯·诺依曼体系结构与五大部件", "section": "S1", "deck": "D1", "pages": [30, 35],
     "topic": "§1.5 计算机系统组成", "level": "高频",
     "evidence": "学习目标页列为重点；p30、p35 两页讲解，课后习题出现两次", "status": "confirmed"},
    {"id": "K02", "name": "CRC 循环冗余校验", "section": "S2", "deck": "D1", "pages": [88],
     "topic": "§1.8 差错控制", "level": "高频", "evidence": "模板卷考过计算题，课件配两道例题", "status": "confirmed"}
  ],
  "excluded": [{"topic": "计算机发展史", "reason": "非考查范围"}]
}
```

| 字段 | 含义 |
|---|---|
| `decks[]` | 课件。`pages` 是总页数，用来校验考点的页码没有越界 |
| `sections[]` | 板块：`id` 是 S1、S2…，`name` 就是蓝图 `allowed_topics` 里要用的名字 |
| `points[].id` | K01、K02…，**全程不变** |
| `points[].pages` | 该考点在课件里的页码，来自考点摘要（digest）的 `[pN]` |
| `points[].topic` | 考点所在的课件小节标题，督学建议里用来指路 |
| `points[].level` | `高频` / `重点` / `常规` 三选一 |
| `points[].evidence` | 一句话：层级和页码为什么这么定 |
| `points[].status` | `draft`（骨架自动带入，未确认）或 `confirmed`。A 段完成要求没有 `draft` |
| `excluded[]` | 明确不考的内容及原因（可选） |

## ★ 补丁 — 整理台账用（`kp apply`）

把所有改动写进一个 JSON，一次应用；写错（板块不存在、K 号不存在）会整体拒绝，不会改坏文件。

```json
{
  "exam": "计算机与网络基础 期末考试（A卷）",
  "sections": [{"id": "S1", "name": "计算机系统"}, {"name": "操作系统"}],
  "move": [{"from": "S3", "to": "S2"}],
  "remove_sections": ["S3"],
  "set": [
    {"id": "K01", "level": "高频", "evidence": "学习目标页列为重点"},
    {"id": "K07", "name": "进程与线程的区别", "section": "S2", "pages": [12, 15]}
  ],
  "merge": [{"id": "K09", "into": "K08"}],
  "remove": ["K11"],
  "add": [{"name": "存储程序原理", "section": "S1", "deck": "D1", "pages": [31], "level": "重点", "evidence": "p31 正文"}],
  "confirm_all": true
}
```

| 键 | 作用 |
|---|---|
| `sections` | 带 `id` 的是改名；只有 `name` 的是新增（自动编 S 号） |
| `move` / `remove_sections` | 整板块移动考点；删除的板块必须先清空 |
| `set` | 改考点的 `name`、`section`、`deck`、`pages`、`level`、`evidence`、`topic`、`status` |
| `merge` | 把一个考点并入另一个（页码合并） |
| `remove` / `add` | 删除、新增考点（新增的自动编 K 号） |
| `confirm_all` | 全部设为已确认——**整理完再用**，不要一上来就确认 |
| `decks` | 改课件记录的 `file`、`path`、`pages`，可带 `note`；`id` 已存在就更新，不存在则新增。源不是 PPT、骨架给的 deck 没有文件名和页数时用，见文末一节 |
| `excluded` | 整体替换"不考内容"清单：`[{"topic": "…", "reason": "…"}]` |
| `source` / `note` | 改台账顶层的 `source` 与备注；考点自己的 `note` 用 `set` |

## ★ blueprint.json — 在 exam-paper-word-edit 原结构上加考点口径（B 段）

原有字段（`total_marks`、`allowed_topics`、`requirements`、`targets`、`questions[].units[].topic_scores / rubric`、`answer_spaces`）不变，见子技能的 `references/assessment-blueprint.md`。新增：

```json
{
  "allowed_topics": ["计算机系统", "数据通信"],
  "meta": {"course": "计算机与网络基础", "paper_title": "计算机与网络基础 期末考试试卷（A）"},
  "questions": [
    {
      "id": "T5", "no": "五、3",
      "type": "计算题", "marks": 6,
      "stem": "…", "answer": "…", "solution": "…",
      "units": [
        {"id": "T5(1)", "marks": 4, "difficulty": "中", "topic_scores": {"数据通信": 4},
         "kp_scores": {"K02": 4}, "kp_aux": ["K10"],
         "rubric": [{"criterion": "写出生成多项式对应的除法算式", "marks": 2}, {"criterion": "余数计算正确", "marks": 2}]},
        {"id": "T5(2)", "marks": 2, "difficulty": "难", "topic_scores": {"计算机系统": 2},
         "kp_scores": {"K01": 2},
         "rubric": [{"criterion": "说明接收端如何判断出错", "marks": 2}]}
      ],
      "answer_spaces": []
    }
  ]
}
```

- `kp_scores`：{K 号: 分值}，合计 = 该单位分值；按板块汇总后 = `topic_scores` 里对应板块的值。
- `kp_aux`：这道题顺带用到的考点，只记覆盖、不计分。
- `no`：卷面上印的题号。蓝图 `id` 就是卷面题号时不用写；各大题内重新编号（一、1…；二、1…）时必须写，它是后面所有文件共用的题号。
- `meta.paper_title` 会成为考点清单、失分聚合里的卷名。

## paper_kp.json — 题号 ↔ 考点 ↔ 分值（`kp export` 生成，B → C）

每题列出主要考点（K 号、名称、分值）、辅助考点、采分点。批改时按它填 `kp`；`status` 用它核对批改计划里的题号是否对得上。

```json
{"no": "五、3", "type": "计算题", "marks": 6,
 "kp": [{"id": "K02", "name": "CRC 循环冗余校验", "marks": 4}, {"id": "K01", "name": "冯·诺依曼体系结构与五大部件", "marks": 2}],
 "aux": ["K10"],
 "rubric": [{"unit": "T5(1)", "criterion": "写出生成多项式对应的除法算式", "marks": 2}]}
```

## ★ marking.json — 在 paper-marker 原结构上对齐 K 号（C 段）

字段含义见子技能的 SKILL.md。链路上的约定：

```json
{
  "paper_title": "计算机与网络基础 期末考试试卷（A）",
  "student": "张三", "paper": "张三-学生卷.docx",
  "full_score": 100, "total_score": 82,
  "questions": [
    {"no": "一、1", "anchor": "题干里的唯一子串", "full": 2, "got": 2, "verdict": "correct"},
    {"no": "五、3", "anchor": "题干里的唯一子串", "full": 6, "got": 3, "verdict": "partial",
     "student_text": "学生原文（带足够上下文保证全卷唯一）", "correction": "正确内容", "comment": "错因。考点：…",
     "kp": ["K02", "K01"], "kp_got": {"K02": 1, "K01": 2}}
  ]
}
```

- `no` 用 `paper_kp.json` 的题号；`kp` 填 K 号。
- `kp_got`（可选）：一题跨多个考点且各考点得分不同时写，合计必须等于该题 `got`。不写时单考点题归该考点，多考点题按分值估摊。
- `student`、`paper`（可选）：学生名与原卷文件名，多人批改时用来区分。
- 逐题 `got` 之和要等于 `total_score`，`full` 之和要等于 `full_score`——`status` 会核对。

## kp_stats.json — 逐考点失分聚合（`kp stats` 生成，C → D）

`papers[]` 是每份卷的逐题得分（含每题得分在各考点间的拆分方式 `mode`）；`kp[]` 按薄弱程度排序，是写督学建议的依据：

```json
{"id": "K02", "name": "CRC 循环冗余校验", "level": "高频", "section_name": "数据通信",
 "deck_name": "第四章 数据通信基础", "topic": "§4.6 差错控制", "pages": [88],
 "marks": 4, "got": 1, "lost": 3, "rate": 0.25, "status": "weak",
 "questions": ["五、3"], "wrong_papers": 1, "priority": 0.75, "estimated_split": 0}
```

- `status`：得分率 < 0.6 为 `weak`（薄弱），≥ 0.8 为 `mastered`（保持），之间为 `review`（待巩固）。阈值可用 `kp stats --weak 0.6 --mastered 0.8` 调整。
- `priority` = 失分率 × 层级权重（高频 1.0、重点 0.9、常规 0.7），只用于排序，不是测量结论。
- `estimated_split` 大于 0 表示该考点的得分率含估摊。
- `untouched[]`：台账里本卷没考的考点；`unlinked[]`：批改计划里对不上台账的考点名（分数在它们之间均摊，是近似值）。

## next_focus.json — 下一轮命题重点（`kp next` 生成）

每个考点一条：得分率、状态、`advice`（加强 / 巩固 / 保持 的方向性建议）、所属课件页；另有本轮未考考点清单。下一轮写蓝图时读它来分配分值。

## 增量：源不是 PPT 时的 digest 与 decks

思维导图（PNG / markmap HTML）、PDF 讲义这类材料没有可提取的课件文件，digest 与台账这样写（做法见 [mindmap-and-template.md](mindmap-and-template.md) §1）：

- digest 首行的页数说明写明来源与页码口径，例如 `原课件 95 页 · 依据思维导图（第一章计算机系统概述-思维导图.png）整理，页码为导图上标注的原课件页码`；`[pN]` 只抄材料上真实标注的原课件页码，没标的条目不带。
- `kp skeleton` 找不到同名课件文件，deck 生成 `{"id": "D1", "file": "<digest 名>", "path": "", "pages": null}`，并提示"未知总页数"。用补丁的 `decks` 补上：

  ```json
  "decks": [{"id": "D1", "file": "第三章 信息与计算机.mindmap.png",
             "path": "D:/课件/第三章 信息与计算机.mindmap.png", "pages": 130,
             "note": "思维导图（导图页脚标注的原课件页数；页码为导图上标注的原课件页码）"}]
  ```

  `pages` 填材料上标注的原课件总页数，只用于校验考点页码不越界；`file` 写真实文件名，`kp show`、考点清单、失分聚合、薄弱导图里显示的课件名就是它（不带扩展名）。
