# 短上下文模型运行指引（混元等）

## 适用范围与地位

当运行模型的可用上下文较小（如混元等短上下文模型），按本指引组织执行，避免一次性载入 `SKILL.md` 与全部 `references/` 后上下文溢出、规则遵循度下降。

本指引是对 `SKILL.md` 和现有 references 的**补充**，不替代它们：所有命题、排版、交付的领域规则仍以原文为准。本指引只规定「何时读什么、如何分阶段、如何落盘」。若与 `SKILL.md` 冲突，以 `SKILL.md` 为准。

## 三条核心原则

1. **分阶段，按需加载**：每个阶段只加载本阶段必需的指令与参考小节，用完即释放上下文；阶段结论立即写入工作目录文件。
2. **中间产物一律落盘**：蓝图、逐题卡、解答、采分点、题号对应关系写入 `work/` 下的 JSON/Markdown 文件，后续阶段从文件读取，不靠上下文记忆。
3. **确定性核对交给脚本**：分值/时间用 `check_blueprint.py`、作答空间用 `answer_space.py` 核对，不靠心算或记忆。脚本通过不等于内容合格，仍需人工审查。

## 分阶段工作流

把整卷任务拆成 S0—S5 六个阶段。每阶段独立执行「加载 → 处理 → 落盘」，阶段之间不保留上一阶段的正文推理，只保留落盘文件路径。

| 阶段 | 目标 | 本阶段加载 | 落盘产物 |
|---|---|---|---|
| S0 归整输入 | 汇总学科、范围、学情、总分、题型/题数/分值、难度、版式与必考项 | `SKILL.md` 第 1 节 | `work/input.md` |
| S1 命题蓝图 | 板块 → 考点 → 分值/难度分配；模板与课件分工 | `SKILL.md` 第 2 节 + `assessment-blueprint.md` 的「优先级与可行性」「权重形成」「分值归属和难度」「可供脚本核对的数据结构」 | `work/blueprint.json`，并跑 `--stage plan` 核对 |
| S2 逐题方案 | 逐题记录题型、分值、考点、难度、呈现方式、图表、时间、作答方式 | `SKILL.md` 第 3 节 + `answer-space-components.md` 的「先选择作答方式」「逐小问记录空间」 | `work/questions.md`，并把 `answer_spaces` 回填进 blueprint |
| S3 出题与采分 | 逐题：题干 → 图表/公式 → 解答 → 采分点；完成后反算分值 | `SKILL.md` 第 4 节 + `assessment-blueprint.md` 的「多学科作答与评分」中对应学科的一条 | 更新 `work/blueprint.json` 的 `rubric`/`topic_scores`，跑 `--stage final` 核对 |
| S4 生成 Word | 试题卷 + 答案卷 | `SKILL.md` 第 5 节 + `word-layout.md` 按主题分段读取（见按需加载索引） | `work/试题卷.docx`、`work/答案与评分标准.docx` |
| S5 核验交付 | 内容/分值/页面核验；考点清单；入交付文件夹 | `SKILL.md` 第 6 节 + `word-layout.md` 的「双重核验」「字体设置与保存后核查」 | `考点清单.xlsx` + 交付文件夹内三份成品 |

## 按需加载索引（关键）

**不要一次性读取三份 reference 全文。** 只加载下表列出的小节：

- `references/assessment-blueprint.md`
  - S1 读：「优先级与可行性」「权重形成」「分值归属和难度」「可供脚本核对的数据结构」
  - S3 读：「多学科作答与评分」中与本学科对应的一条（一次只读一条）
- `references/answer-space-components.md`
  - S2 读：「先选择作答方式」「逐小问记录空间」「调用组件」
  - S5 读：「逐小问记录空间」末尾的 `answer_space.py` 运行与校验说明
- `references/word-layout.md`
  - S4 分段读，一次只读一个主题：「默认页面与字体」「卷首、题号与选项」「图形、图表与表格」「LaTeX 与 Word 公式」「按实际书写量留白」「答案与评分标准」
  - S5 读：「双重核验」「字体设置与保存后核查」
  - 「默认参数的参考来源」仅在需要复刻指定年份/卷别时打开，不必每次都读

## 上下文预算规则

- 每次只把一个 reference 的一个主题小节读入上下文；读完立即把结论写入 `work/`，不在上下文里保留原文。
- 长试卷按大题或每 10 题一批生成：一批的题干 + 解答 + 采分点写完落盘后，再处理下一批；最终合并成卷。
- 公式、材料、图表源数据写入 `work/` 独立文件，Word 生成阶段从文件读取，不在上下文中反复粘贴长 LaTeX 或材料原文。
- 需要核对事实时优先跑脚本或查 `work/` 落盘文件，不把整卷重新读入上下文逐条比对。
- 输出分卷、分文件交付，避免在一个回复里同时展开试题卷与答案卷全文。

## 极简降级流程（上下文严重不足时）

当连分阶段加载都困难时，按最小闭环执行，并在交付时明确说明降级项：

1. 只生成蓝图 JSON（分值/题型/考点/难度），跑 `check_blueprint.py --stage final` 通过。
2. 逐题生成题干 + 采分点并落盘为结构化记录，分值合计对齐蓝图。
3. 生成试题卷与答案卷 Word；若跳过逐页渲染核验，须明确声明「未完成页面核验」，不得声称已全部检查。
4. 考点清单从最终试卷反算生成。
5. 交付到源文件夹下新建的交付文件夹，工作记录留在 `work/`。

极简流程仍不得省略以下五项：分值合计校验、采分点合计等于题分、答案不泄漏到学生卷、考点清单分值合计等于总分、交付文件夹与工作记录分离且不动其他文件/文件夹。

## 脚本命令速查

在本次任务的工作目录执行，`python` 为环境解释器的占位符：

```text
python scripts/check_blueprint.py work/blueprint.json --stage plan  --report work/plan-check.json
python scripts/check_blueprint.py work/blueprint.json --stage final --report work/final-check.json
python scripts/answer_space.py  work/blueprint.json --stage plan  --report work/space-plan.json
python scripts/answer_space.py  work/blueprint.json --stage final --report work/space-final.json
```

`check_blueprint.py` 与 `answer_space.py` 仅用 Python 标准库；`word_components.py` 需要 `python-docx>=1.1,<2`。脚本只核对算术与所填记录，不代替学科内容审查，也不判断留白是否够真实作答。
