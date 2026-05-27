# 引擎：管理编号与标题样式（Numbering Engine）

**触发时机**: skill.md 中写道"读取标题样式与编号体系"时调用本文件。

**输入**:
- 模板 docx

**输出**:
- 模板标题样式名（一级/二级/三级/四级的 `style.name`）
- 模板编号体系（abstractNum / num 结构）
- 模板 TOC 机制类型（\o / \t / \f / 无）
- numbering level ↔ 标题层级绑定（ilvl=0/1/2/3）

**关联引擎**:
- toc-engine.md: 消费 TOC 机制类型，决定 TOC 域开关
- word-engine.md: 消费标题样式名，用于章节定位

---

# 十六、编号规则

## 16.1 编号层级映射

| 层级 | 含义 | 格式 |
|------|------|------|
| 一级标题 | 功能模块 | `4`、`5`、`6` |
| 二级标题 | 固定结构 | `4.1`、`4.2`、`4.3` |
| 三级标题 | 页面/策略子目录 | `4.4.1`、`4.4.2` |
| 四级标题 | 页面/策略详情 | `4.4.1.1`、`4.4.1.2` |

## 16.2 编号方案（必须使用 Word 自动编号）

章节编号必须完全来自 Word multilevel numbering。

正文标题文本必须仅包含功能名称本身，禁止手写编号前缀。

例如禁止：

```text
4 会话监控页
```

正文标题文本必须仅包含：

```text
会话监控页
```

章节编号必须完全来自 Word numbering definition。

禁止：

- 手写章节编号
- 文本模拟编号
- 编号与 Word numbering 重复

## 16.3 Word 自动编号的三层结构

```
w:abstractNum（抽象编号定义 — 定义各级别的编号格式、字体、缩进）
  ↳ w:num（编号实例 — 引用 abstractNum，绑定到具体样式）
      ↳ w:numPr/w:ilvl（段落引用 — 段落绑定到编号实例的某个级别）
```

**编号层级绑定规则：**

| 标题层级 | numbering ilvl |
|----------|----------------|
| 一级标题 | ilvl=0 |
| 二级标题 | ilvl=1 |
| 三级标题 | ilvl=2 |
| 四级标题 | ilvl=3 |

必须复用模板已有 numbering definition。

如果模板编号体系无法继续递增，必须扩展原 numbering definition。

禁止新建独立 numbering 体系。

## 16.4 固定结构编号的协调规则

动态区新生成的一级章节编号从 4 开始连续递增。每个一级章节内部的子章节编号（X.1 ~ X.6）通过 Word 自动编号自动生成——不需要 AI 手动计算每个子章节的编号。

但如果模板的 numbering definition 在删除旧段落后无法自动重置起始编号，必须在 XML 层面重置 `w:numPr`。

---

# 十七、标题样式识别与模板元数据提取规则

## 17.1 标题样式动态读取

禁止写死：

- Heading 1
- 新标题1
- 标题1

必须动态读取模板已有标题样式。

读取方式：

1. 遍历模板正文段落；
2. 找到已有一级、二级、三级标题；
3. 读取 `para.style.name` 获取真实样式名；
4. 新增正文时统一复用该样式。

必须确保标题绑定正确的 Word Outline Level：

| 标题层级 | Outline Level |
|----------|---------------|
| 一级标题 | Outline Level 1 |
| 二级标题 | Outline Level 2 |
| 三级标题 | Outline Level 3 |
| 四级标题 | Outline Level 4 |

新增标题时，必须确保 paragraph outline level 正确写入 Word XML。

禁止：

- 只靠样式名判断标题层级
- 只靠文本判断标题层级
- 直接读取 `w:pStyle/w:val`
- 新增默认 Heading 样式污染模板

必须使用：

```python
para.style.name
```

获取 Word 解析后的真实样式名。

## 17.2 模板元数据提取清单（必须逐项提取）

从模板 docx 中提取以下元数据，用于后续所有 Word 操作：

| 元数据项 | 提取方式 | 用途 |
|----------|----------|------|
| 一级标题 style.name | 遍历 → 找到编号为 4 的一级标题 → 读取 style.name | 新增一级标题的样式绑定 |
| 二级标题 style.name | 找到第一个 `4.1` 二级标题 → 读取 style.name | 新增二级标题的样式绑定 |
| 三级标题 style.name | 找到第一个 `4.x.1` 三级标题 → 读取 style.name | 新增三级标题的样式绑定 |
| 四级标题 style.name | 找到第一个 `4.x.x.1` 四级标题 → 读取 style.name | 新增四级标题的样式绑定 |
| 标题 numbering definition | 读取文档 `w:abstractNum` 和 `w:num` 结构 | 新增段落的编号绑定 |
| 正文/表格/说明文字样式名 | 从模板中提取非标题段落样式名 | 正文、表格、说明文字的样式绑定 |

## 17.3 标题样式与 TOC 机制检测规则（供 toc-engine.md 消费）

**本节的输出是 toc-engine.md 的输入。**

新增标题时必须确保 paragraph outline level 正确写入 Word XML。

TOC 目录只抓取 Outline Level 1-3。

**关键：必须先检测模板的 TOC 是哪种机制，再决定生成策略。**

检测方法：

1. 读取文档 `word/settings.xml`，检查 `<w:updateFields>` 是否设置
2. 遍历所有正文样式，检查哪些样式定义了 `<w:outlineLvl>` 且值为 0/1/2
3. 确认模板使用哪个 Outline Level 作为 TOC 基准
4. 检测模板 TOC 域开关：
   - `\o` → outline level 驱动（最常见）
   - `\t` → 自定义样式驱动（按 style name 收集）
   - `\f` → TC field 驱动（正文中有 `{ TC "..." \l N }` 标记）
5. 如果无 TOC 域，说明模板是纯文本目录

## 17.4 样式名兼容策略

模板标题样式的 style.name 可能因创建工具和语言版本而异：

- 中文 Word 模板可能出现 `标题 1`、`标题1`、`新标题 1` 等变体
- 英文 Word 模板可能出现 `Heading 1`、`heading 1`、`heading1` 等变体
- 自定义模板可能出现完全自定义的样式名

处理方式：

1. 优先通过 `para.style.name` 获取真实样式名
2. 如果样式名匹配多种范式，按编号范围（4~N）和 Outline Level 共同判断
3. 如果模板样式完全自定义，以 `style.name` 实际值为准，不做翻译或映射

## 17.5 模板样式完整性验证

生成前检查模板是否满足生成条件：

1. 至少存在 4 个不同层级的标题样式
2. 模板存在至少一个 numbering definition
3. 如果没有一级标题到四级标题的全套样式，生成前必须补全（复制最接近的样式）
