# kos-prd-generator 拆分版

使用方式：触发 `skill.md` 中的 triggers。`skill.md` 是唯一入口，其余 md 为执行阶段引擎文件。

文件结构：

```text
kos-prd-generator/
├── skill.md
├── zone-engine.md
├── toc-engine.md
├── numbering-engine.md
├── word-engine.md
└── validator.md
```

说明：原 `SKILL2(7).md` 的规则已按职责拆分；原文规则只做迁移。新增内容仅为多文件调度规则与各引擎输入/输出契约。
