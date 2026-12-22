---
name: exam-prepare
description: 考试全流程技能，一条链路打通五段——从课件提炼考点 → 按考点命制基础卷和提高卷（支持单卷，各附答案与考点清单）→ 批改学生卷（红色标注与批改报告）→ 督学建议（薄弱考点指回课件页）。各段用同一份考点台账（K 号）衔接，可只跑其中任意一段。内含三个子技能 powerfocus_example、exam-paper-word-edit、paper-marker 及全部随包依赖。用户提到课件出卷、组卷命题、提炼考点、试卷批改、失分分析、学习建议、督学、复习导图、按薄弱点再出卷等时使用。
license: MIT
metadata:
  version: 1.2.0
  agents: [workbuddy, codebuddy, qwen-code, tongyi, trae, coze, doubao, zhipu-glm, kimi, deepseek, minimax, hunyuan, claude-code, openai-codex]
  invocation: 自然语言描述需求即可；支持 $技能名 / @技能名 的平台直接点名
  compatibility: "Python 3.8+（Windows 用 python 或 py -3；Linux / macOS 及云端沙箱用 python3）。纯 Python 依赖随包自带（vendor/），无需安装；lxml 等二进制依赖缺失时运行 doctor --fix，用随包 wheels/ 离线安装（Windows x64 · Python 3.14）；其他平台或 Python 版本按 requirements.txt 联网安装，PyPI 不可达时换国内镜像源。页面渲染核验需要 Word（Windows）或 LibreOffice；可编辑公式需要 MS Office 或 pandoc；知识导图需要 Pillow 与中文字体（Windows 微软雅黑 / macOS 苹黑）；缺少时降级并在交付时如实说明。"
---

# exam-prepare：课件 → 考点 → 试卷 → 阅卷 → 督学建议

把"从课件到学习建议"做成一条不断链的流水线：**考点 ID（K01…）在五个阶段里始终不变**。每一段只读上一段的交接物、只写下一段的交接物；脚本负责校验、汇总和交付，判断（哪个是重点、题怎么出、分怎么判、建议怎么给）由你完成。

```
课件 ─A─▶ kp.json 考点台账 ─B─▶ blueprint.json ─▶ 试题卷.docx · 答案卷.docx · 考点清单.xlsx · paper_kp.json
                                                                      │ C
学生卷 + 答案卷 ─▶ marking.json ─▶ 批改卷.docx · 批改报告.md ─▶ kp_stats.json ─D─▶ 督学建议.md · next_focus.json（下一轮命题）
```

## 分工（不越界）

| 段 | 负责的子技能 | 读 | 写（交接物） | 不做 |
|---|---|---|---|---|
| A 课件→考点 | powerfocus_example | 课件全文 | `kp.json`：考点 + K 号 + 课件页 + 层级 | 不命题、不分分值 |
| B 考点→试卷 | exam-paper-word-edit | `kp.json`、考试要求（可含模板卷） | `blueprint.json` → 两卷 docx、考点清单.xlsx、`paper_kp.json` | 不判分 |
| C 试卷→阅卷 | paper-marker | 学生卷、答案卷、`paper_kp.json` | `marking.json` → 批改卷、批改报告.md | 不写学习建议（交给 D） |
| D 阅卷→督学 | exam-prepare 链路层 | `kp_stats.json`、`kp.json` | 督学建议.md、`next_focus.json` | 不改分、不改卷 |
| 胶水 | `scripts/exam_prepare.py` | 各段交接物 | 校验、汇总、状态、交付 | 不替你做学科判断 |

## 平台适配（国内主流 Agent 平台）

各平台消费同一份标准结构：**技能文件夹 = 技能名 + SKILL.md**，不需要平台专属清单。平台只读 `name` + `description` 两个字段时，frontmatter 里其余字段（`license` / `metadata` / `compatibility`）会被忽略，不影响加载；技能市场需要展示信息时，取 `agents/openai.yaml` 的 `display_name` / `short_description` / `default_prompt`，字段名不同的平台按其规范映射，内容不变。

| 平台 | 技能放哪 | 怎么调用 | 注意点 |
|---|---|---|---|
| 腾讯 WorkBuddy / CodeBuddy | 个人技能目录，或整个文件夹打 zip 拖入工作台 | `$exam-prepare` 或直接描述需求 | 桌面环境，Word COM 可用，能力最全 |
| 阿里 Qwen Code / 通义灵码 / 百炼 | 仓库或项目的 `skills/` 目录；百炼 Agent 挂载技能包 | `$exam-prepare` / `@exam-prepare` / 描述需求 | 云端沙箱多为 Linux，见下方「沙箱环境」 |
| 字节 Trae / 扣子 Coze / 豆包 | Trae 技能目录；Coze 上传为技能或插件资源 | 点选技能或描述需求 | 平台不提供 Python 执行时，只做不依赖脚本的段并说明 |
| 智谱 GLM / CodeGeeX / BigModel | 技能目录或项目内 `skills/` | 描述需求 | 短上下文型号走文件态，见「模型与上下文」 |
| Kimi / DeepSeek / MiniMax / 混元 | 同上 | 描述需求 | 长上下文可把页地图留在上下文，其余一律落文件 |
| 讯飞星火 / 文心 / 钉钉·飞书 AI 助理 | 平台技能或知识库上传 | 描述需求 | 无脚本执行能力时交付 A 段要点与 D 段建议，其余如实说明 |

**沙箱环境（Linux 容器 / 云端工作台）**

- 解释器写 `python3`（Windows 才写 `python` / `py -3`）；路径用正斜杠；工作目录建在平台可写区（`/workspace`、`/mnt/data`、用户主目录），别写进只读挂载。
- `wheels/` 是 Windows x64 · Python 3.14 的，Linux 沙箱用不上。缺失依赖按 `requirements.txt` 联网装，PyPI 慢或不可达时换国内镜像：`pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple`（备选 `https://mirrors.aliyun.com/pypi/simple/`）。`vendor/` 里的纯 Python 包已随包，不需联网。
- 没有 Word（COM）与 MS Office：页面渲染走 LibreOffice（`soffice`），公式退化为图片，导图退化为 SVG——照实写进交付说明，不声称已核验。
- 写文件一律用平台的写文件工具（文件工具 / write_file / 编辑器），不用 `cat >`、`echo >` 或 PowerShell 重定向；输出统一 UTF-8。

**模型与上下文**

- **状态放文件**：页地图、要点文件、蓝图、批改计划、交接物全在工作目录里；对话被压缩、截断或换模型后，重新读文件，不凭记忆续跑。
- **按段加载**：只读当前段的子技能 SKILL.md（A 读 `skills/powerfocus_example/`，B 读 `skills/exam-paper-word-edit/`，C 读 `skills/paper-marker/`），细节再查 `references/`。
- **短上下文 / 快思考型号**：每段做完就跑一次 `status`，别把脚本原始输出整段留在上下文；A 段量大时可只交付考点摘要（digest），导图后补。
- **推理型模型**（思维链会回传并占上下文）：思考深度只留给 A 段定层级、B 段命题、C 段判分、D 段建议；跑脚本、抄输出保持低。
- **原生读图的型号**可直接看渲染出的逐页 PNG 做页面核验；没有的按 `doctor` 结论说明未核验。

## 第 0 步：运行前检查（每次任务开始必做，一次即可）

```bash
python "<skill_dir>/scripts/exam_prepare.py" doctor      # Linux / macOS / 云端沙箱写 python3
```

`<skill_dir>` 指本技能所在目录。这条指令用随包夹具把**每个子技能真实跑一遍**（在临时目录里做，约 5 秒，不碰用户文件），末尾印出**依赖、分工、结论**三行。照结论行事：

- **全链路可用** → 继续。
- **有 DEGRADED** → 该能力降级（公式改图片、导图只出 SVG、无法页面渲染等），用到时照实说明，不声称已核验。
- **有 FAIL** → 按「修复」行处理后重跑；修不好就只做不受影响的段，并告知用户。Windows 用 `doctor --fix` 走随包 wheels 离线装；Linux / macOS / 云端沙箱用 `pip install -r requirements.txt`（必要时加国内镜像源，见「沙箱环境」）。
- 同一会话不重复跑；换了机器、装了依赖或换了 Python 才重跑。`--quick` 跳过导图绘制与渲染，不算完整检查。

## 判断入口，建工作目录

| 用户要什么 | 入口 | 走哪几段 |
|---|---|---|
| 按课件出卷，考完批改，再给学习建议 | full | A → B → C → D |
| 只出卷、组卷、命题（有课件） | paper | A → B |
| 只出卷（无课件，直接给范围） | paper | B（`kp.json` 随蓝图一并写，没有课件页） |
| 只批改，可带学习建议 | marking | C → D |
| 只提炼考点、画复习导图 | — | A（到 `kp.json` 与导图为止） |
| 按上次考试的薄弱点再出一卷 | — | 读上一轮 `next_focus.json` → B →（C → D） |

工作目录放在**源文件夹之外**、自己可写的地方（源文件夹 = 课件或试卷所在的文件夹）：

```bash
python "<skill_dir>/scripts/exam_prepare.py" init --work "<工作目录>" --name "<考试名>" --source "<源文件夹>" --entry full|paper|marking
```

每做完一段运行 `python "<skill_dir>/scripts/exam_prepare.py" status --work "<工作目录>"`：它逐段核对交接物，印出哪段完成、哪段有问题，以及下一步。

## 五段流程

**组卷先定卷数。** 用户要求双卷、一易一难，或只说“组卷”而未限定卷数时，共用 A 段台账，按[基础卷与提高卷](references/paired-papers.md)分别命题、验算和交付。明确只要一份、只改现有卷或指定同难度平行卷时，按指定卷数与难度走常规 B 段。下文单卷流程中的“两卷 docx”指同一次考试的试题和答案。

详细命令见 [references/pipeline.md](references/pipeline.md)，数据格式见 [references/chain-format.md](references/chain-format.md)。子技能文档里的 `scripts/…`、`references/…` 都相对该子技能自己的目录。

**A 课件→考点** — 读 `skills/powerfocus_example/SKILL.md` 走它的流水线（全文提取 → 通读精读 → ★ 分级 → 画导图）。每个课件用 `exam_prepare.py deck` 把全文提取到 `courseware/<课件名>.txt`（老版 .ppt 同样支持；页数未知时 digest 不带页码），通读后写考点摘要 `courseware/<课件名>.digest.md`：`##` 小节分组，每条 `★? 关键词：属性 [pN]`——★ 只照抄课件自己的 教学重点/能力要求/本章小结 分级，`[pN]` 取自提取文本的 SLIDE 标记；需要知识导图时按该子技能 Step 4 填 spec 渲染，PNG 放进 courseware/。全部课件做完后：`kp skeleton` 生成台账骨架（考点自动带 K 号与课件页）→ `kp show` 看一遍 → 写一个补丁用 `kp apply` 定板块名、层级（高频/重点/常规）、合并与删除。课件自己标为掌握/重点的内容（digest 里带 ★）是定层级的重要依据。门槛：`status` 显示 A 段完成（无错误、无草稿）。

**B 考点→试卷** — 读 `skills/exam-paper-word-edit/SKILL.md`，按它的 1—6 节做。写 `blueprint.json` 时：`allowed_topics` 用台账里的板块名；每个评分单位加 `kp_scores`（考点 K 号→分值，合计等于该单位分值），可选 `kp_aux` 记辅助考点。出完题后依次：`check_blueprint.py --stage final`、`answer_space.py --stage final` → 用 `scripts/paper_kit.py` 写构建脚本生成两卷（LaTeX 公式用 `$...$` 包住）→ `scripts/docx_render.py` 渲染并逐页核验 → `kp export` → `kp xlsx`。门槛：`status` 显示 B 段完成。

**C 试卷→阅卷** — 读 `skills/paper-marker/SKILL.md`。判分时 `kp` 填 `paper_kp.json` 里的 K 号；一题跨多个考点且各考点得分不同，就用 `kp_got` 写明每个考点得几分（不写则按分值估摊，表里会标"估摊"）。回写并核验后运行 `kp stats`，把它印出的逐题得分表和考点得分率表写进批改报告。门槛：`status` 显示 C 段完成。

**D 阅卷→督学** — 读 `references/pipeline.md` 的 D 段。按 `kp_stats` 的薄弱顺序写 `督学建议.md`：每个薄弱考点写到"看课件的哪一页（台账里有）→ 重做本卷哪道错题 → 练什么"，再给复习顺序与安排；高频或重点且薄弱的排最前。`kp next` 生成下一轮命题重点；`kp weakmap` 可生成薄弱考点导图（失分考点玫红高亮）。门槛：`status` 四段全部完成。

**交付** — `deliver paper` 与 `deliver marking`：在源文件夹下新建 `试卷_<考试名>_YYYYMMDD`、`批改_<考试名>_YYYYMMDD`（同名自动追加 -2、-3），只放成品。

## 跨段铁律

1. **K 号全程不变**：考点清单、批改计划、督学建议说的必须是同一个 K 号；对不上时 `status` 会报。
2. **源文件夹只进成品**：只在其中新建交付目录，不重命名、移动、删除或修改任何既有文件；工作记录全部留在工作目录。
3. **学生卷只读**：批注一律写在副本上。
4. **脚本管算，你管判断**：分值合计、口径一致、得分率交给脚本，不心算；脚本的排序分是排序参考，不写成测量结论。
5. **没做的如实说**：未做页面核验、公式用了图片、得分是估摊、考点是归纳而非教师提供——都写进交付说明。
6. **子技能规则以各自 SKILL.md 为准**，本文件只加链路约定。
7. **中文输出**。Windows 上含 LaTeX 的 JSON 用文件工具写、反斜杠双写；读不了的 JSON 先跑 `scripts/jsonfix.py`。
8. **换平台不改流程**：换宿主、换模型、换沙箱，五段流程、交接物文件名、K 号规则都不变；变的只有解释器写法（`python` / `python3`）、依赖安装方式（wheels 离线 / 镜像源联网）和降级说明。

## 调用方式

- 支持 `$技能名` / `@技能名` 的平台（WorkBuddy、CodeBuddy、Qwen Code、Trae 等）写 `$exam-prepare`；其余平台在任务里点名本技能或直接描述需求即可（如"按这些课件出一份卷，考完帮我批改"）。
- 平台技能市场需要展示信息时，用 `agents/openai.yaml` 的三项；字段名不同时按平台规范映射，内容不变。
- 实际请求始终优先：用户只要其中一段时，只做那一段。
