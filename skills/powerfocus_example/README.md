# powerfocus_example

课件要点总结 + 知识思维导图技能包(Claude/agent skill 格式)。
与 `powerfocus/`(先定性再聚焦的省 token 阅读技能)互补:本包面向**全文精读**场景——
用户发来教学/培训课件,要求"总结重点 / 画思维导图",需要逐份精读、按课件自身的考点分级(★)
产出要点总结,并为每份课件渲染一张双侧思维导图 PNG。

实测记录:课程章节 5 份(418 页)+ 混合样本集 14 份(含 2 份老版二进制 .ppt),共 19 份全部成功。

## 安装

把整个 `powerfocus_example/` 目录复制到宿主的技能目录(如 `~/.zcode/skills/`)或打包为插件,
保持 `SKILL.md` 位于包根。宿主会读取 frontmatter 的 `description` 决定何时触发。

## 包结构

```
powerfocus_example/
├── SKILL.md                        技能主文件:工作流 + 硬规则 + QA 清单
├── references/extraction-and-qa.md 深度参考:解析细节 / .ppt 二进制原子 / 字形 / 布局不变量
├── scripts/
│   ├── extract_text.py             .pptx → 全文(zipfile + ElementTree,纯标准库)
│   ├── ppt_bin_extract.py          老版 .ppt → 全文(扫描 TextCharsAtom/TextBytesAtom)
│   ├── mm_engine.py                render(spec):整洁树布局 + 左右镜像 + 贝塞尔连线 + 2x 超采样
│   └── mindmap_template.py         spec 模板:复制、填 SPECS、运行
├── examples/                       (预留)
├── LICENSE / CHANGELOG.md
```

## 快速上手(手动复现)

```bash
python -I scripts/extract_text.py "课件.pptx" > 课件.txt
# 通读 课件.txt → 填写 spec(复制 mindmap_template.py)
python -I scripts/mindmap_template.py
```

## 与 powerfocus 的分工

| | powerfocus | powerfocus_example |
|---|---|---|
| 读法 | 只读 ~20% 关键页,逐页命名 | 全文提取并精读 |
| 产物 | 一图命名每一页 | 每课件一张知识导图 + ★分级要点总结 |
| 适用 | 快速理解/消化任意 deck | 教学/培训课件的重点总结与复习 |
