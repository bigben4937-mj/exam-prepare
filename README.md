# exam-prepare

考试全流程技能（v1.2.0）：**课件 → 考点 → 试卷 → 阅卷 → 督学建议**。组卷支持同范围的基础卷和提高卷，各自附答案、评分标准与考点清单。也可以指定单卷或只跑其中一段。[双卷命题与命令](references/paired-papers.md)

把三个独立技能封装成一个完整技能，并补上它们之间原本缺失的衔接与随包依赖（v1.1.0 起，A 段的课件阅读子技能为 powerfocus_example——全文精读 + ★ 分级 + 知识导图）：

| 段 | 子技能 | 交接物 |
|---|---|---|
| A 课件→考点 | [powerfocus_example](skills/powerfocus_example/SKILL.md) v0.1.0 | `kp.json` 考点台账（考点、K 号、课件页、层级） |
| B 考点→试卷 | [exam-paper-word-edit](skills/exam-paper-word-edit/SKILL.md) v0.5.0 | `blueprint.json` → 试题卷、答案卷、考点清单.xlsx、`paper_kp.json` |
| C 试卷→阅卷 | [paper-marker](skills/paper-marker/SKILL.md) v0.1.0 | `marking.json` → 批改卷、批改报告.md |
| D 阅卷→督学 | exam-prepare 链路层 | `kp_stats.json` → 督学建议.md、`next_focus.json`（下一轮命题重点） |

```
课件 ─A─▶ kp.json ─B─▶ blueprint.json ─▶ 试题卷 · 答案卷 · 考点清单.xlsx · paper_kp.json
                                                  │ C
学生卷 ─▶ marking.json ─▶ 批改卷 · 批改报告 ─▶ kp_stats.json ─D─▶ 督学建议 · next_focus.json
```

## 运行前检查

每次任务开始先跑一条指令，它用随包夹具把每个子技能真实跑一遍，印出依赖、分工与结论：

```bash
python "<技能目录>/scripts/exam_prepare.py" doctor
```

## 兼容的 Agent

| Agent | 加载方式 | 安装位置（个人技能目录） |
|---|---|---|
| ZCode | 原生 Agent Skills | `~/.zcode/skills/exam-prepare/` |
| DeepSeek Harness | 原生读取 SKILL.md | 仓库或项目的 `skills/` 目录 |
| WorkBuddy | 能力包（SKILL.md + scripts/references）；可拖拽 zip | 个人技能目录 |
| Claude Code | 原生 Agent Skills | `~/.claude/skills/exam-prepare/` |
| OpenAI 系 | 原生 Agent Skills，`agents/openai.yaml` 提供展示信息 | 对应技能目录 |
| 混元等短上下文模型 | 五段靠文件衔接，每段只加载该子技能的 SKILL.md | 随宿主的技能目录 |

各 Agent 消费同一份标准结构（技能文件夹 = 技能名 + SKILL.md），不需要平台专属清单。

## 安装

把整个 `exam-prepare/` 文件夹拷入上表对应目录：

```bash
cp -r exam-prepare ~/.zcode/skills/          # ZCode
cp -r exam-prepare ~/.claude/skills/         # Claude Code
```

WorkBuddy 可把 `exam-prepare/` 打成 zip 拖入工作台。安装后跑一次 `doctor` 确认全绿。

## 依赖

技能包自带依赖，设计目标是"拷过去就能跑"：

| 位置 | 内容 | 用途 |
|---|---|---|
| `vendor/` | python-docx、openpyxl、latex2mathml、typing_extensions、et_xmlfile 的**源码** | 纯 Python，免安装；环境里没装时脚本自动回退到这里 |
| `wheels/` | 上面几个包加上 **lxml、pywin32、Pillow** 的 wheel（Windows x64 · Python 3.14） | 二进制依赖缺失时 `doctor --fix` 从这里离线安装，不联网 |
| `requirements.txt` | 同一批依赖的版本清单 | 其他平台或 Python 版本：`pip install -r requirements.txt` |

随包无法携带、只能运行时查找的：

- **页面渲染**：Word（Windows，通过 COM）或 LibreOffice。都没有时保留 DOCX，交付时如实说明未做页面核验。
- **可编辑公式**：MS Office 自带的 `MML2OMML.XSL`，或 pandoc。两者都没有时公式须改为图片并说明。
- **知识导图**：Pillow 与中文字体（Windows 微软雅黑 / macOS 苹黑）。缺 Pillow 时 doctor 尝试带 Pillow 的其他解释器（如 zcode-python），仍没有则只交付考点摘要并说明。
- **中文字体**：宋体、黑体、Times New Roman 等由系统提供。

`doctor` 会逐项探测并说明缺什么、影响哪一段、怎么修。

## 用法

"根据这些课件出一份期末卷，考完帮我批改，再给学习建议。"——全链路。

"参照模板卷的题型分值，按这章课件出一份单元检测。"——只出卷（A → B）。
"批改这份试卷，答案在附件，按采分点给分并红色标注。"——只批改（C → D）。

支持 `$技能名` 语法的 Agent（ZCode、WorkBuddy）写 `$exam-prepare`；其余 Agent 直接描述需求或点名本技能。完整流程见 [SKILL.md](SKILL.md) 与 [references/pipeline.md](references/pipeline.md)。

交付位置沿用原有约定：成品放进课件或试卷所在源文件夹下新建的 `试卷_<考试名>_YYYYMMDD`、`批改_<考试名>_YYYYMMDD`，工作记录留在 Agent 自己的工作目录，不改动源文件夹里的其他文件。

## 目录结构

```
exam-prepare/
├── SKILL.md                    总入口：分工表、运行前检查、五段流程、跨段铁律
├── references/
│   ├── pipeline.md             全链路作业手册（每段的命令、门槛、交付、部分入口）
│   └── chain-format.md         交接物格式（kp.json、补丁、蓝图扩展、批改约定、聚合结果）
├── skills/                     三个子技能，原样内嵌，各自仍可独立使用
│   ├── powerfocus_example/      A：课件全文提取（pptx / 老版 ppt）、★ 分级考点摘要、双侧知识导图
│   ├── exam-paper-word-edit/    B：命题蓝图、答题空间、Word 排版组件
│   └── paper-marker/           C：抽卷、红色回写、批注
├── scripts/
│   ├── exam_prepare.py         统一入口：doctor / init / deck / status / kp … / deliver
│   ├── ep_doctor.py            运行前自检
│   ├── ep_chain.py             链路状态与交付（deck 全文提取也在这里）
│   ├── ep_kp.py                考点台账与阶段交接（骨架、补丁、导出、考点清单、失分聚合、薄弱导图）
│   ├── paper_kit.py            出卷排版工具箱 + LaTeX→OMML 公式（Office XSL / pandoc 双引擎）
│   ├── docx_render.py          docx → PDF → 逐页 PNG（Word / LibreOffice）
│   ├── render_map.py           导图 spec JSON → PNG（封装 powerfocus_example 的 mm_engine）
│   ├── jsonfix.py              蓝图 JSON 里 LaTeX 反斜杠问题的诊断与修复
│   ├── ep_core.py              共用底层
│   └── vendor/                 纯 Python 依赖
├── checks/                     doctor 用的夹具与重建脚本
├── wheels/                     本机平台的二进制依赖
├── agents/openai.yaml
├── requirements.txt · README.md · CHANGELOG.md · LICENSE
```

## 相对三个独立技能的改动

子技能的文档规则与脚本逻辑**原样保留**，改动只有四类：

1. **脚本补丁**：`word_components.py`、`mark_paper.py`、`extract_doc.py` 在没装 python-docx 时回退到随包 `vendor/`；`check_blueprint.py`、`answer_space.py`、`render_doc.py` 等脚本统一 UTF-8 输出（中文 Windows 的管道默认 GBK）。
2. **mm_engine.py 两处补丁**（仅 powerfocus_example）：中文字体按平台回退（原版写死 Windows 微软雅黑路径，可用 `EP_MINDMAP_FONT` 指定）；目标路径打不开时先建目录重试、再落系统临时目录（原版写死回退到无关项目目录）。
3. **文档横幅**：三份子技能 SKILL.md 开头加一段"在 exam-prepare 里使用"的链路约定（路径映射、交接物）。
4. **蓝图扩展字段**：`units[].kp_scores / kp_aux`、题目 `no`——都是可选字段，原脚本不读取它们，子技能单独使用时不受影响。

## License

MIT，见 [LICENSE](LICENSE)。内含的子技能与第三方依赖保留各自许可：powerfocus_example（MIT）、exam-paper-word-edit（MIT，基于 howardhyx/exam-paper-word）、paper-marker（MIT）；vendor/ 与 wheels/ 里的包许可随包保留（python-docx、openpyxl、et_xmlfile、latex2mathml 为 MIT，typing_extensions 为 PSF，lxml 为 BSD，pywin32、Pillow 见各自包内许可）。
