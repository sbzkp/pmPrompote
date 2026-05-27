# 引擎：安全操作 Word 文档（Word Engine）

**触发时机**: skill.md 中写道"删除旧动态区、插入新功能章节"时调用本文件。

**输入**:
- 模板 docx 副本
- zone-engine.md 输出的三区边界（prefix_end_idx, suffix_start_idx）
- numbering-engine.md 输出的标题样式名
- skill.md 输出的功能章节内容

**输出**:
- 旧动态区已删除、新功能章节已插入的 docx
- SDT / sectPr / OLE / rels 完好无损
- 页码连续

**关联引擎**:
- zone-engine.md: 三区边界
- numbering-engine.md: 标题样式名

---

# 二十、章节定位与删除规则（极其重要）

## 20.1 定位规则

定位正文功能章节时，禁止仅通过文本搜索。

因为 TOC 条目、正文标题、正文引用段落可能包含相同文本。

必须同时满足三个条件：

1. 段落属于正文一级标题样式（通过 numbering-engine.md 动态获取的 style.name）
2. 段落文本包含目标章节名
3. 段落编号属于功能章节范围（4 ~ N）

### 遍历范围（极其重要）

**`doc.paragraphs` 只能遍历 body 的直接 `<w:p>` 子元素，遍历不到表格内的段落。**

但企业 PRD 模板中，章节标题经常位于**表格单元格内**。例如：

```
+------------------+
| 4  会话监控页-功能 |   ← 一级标题在 table cell 里
+------------------+
```

如果章节定位只遍历 `doc.paragraphs`，这类标题会被直接漏掉，导致旧功能章节无法被正确删除。

章节标题可能位于以下四种位置：

| 位置 | XML 路径 | `doc.paragraphs` 能否覆盖 |
|---|---|---|
| body 直接段落 | `body/w:p` | 能 |
| 表格单元格内 | `body/w:tbl/w:tr/w:tc/w:p` | **不能** |
| SDT 内容内 | `body/w:sdt/w:sdtContent/w:p` | 能（python-docx 可穿透） |
| 文本框内 | `body/w:p/w:r/w:drawing/.../w:txbxContent/w:p` | **不能** |

章节定位时，**必须同时遍历以下三个来源的全部段落**，缺一不可：

1. **body 直接段落** — `doc.paragraphs`
2. **所有表格单元格内的段落** — `doc.tables[].rows[].cells[].paragraphs`
3. **所有 SDT 内容控件内的段落** — 遍历 body XML 中 `<w:sdt>/w:sdtContent/w:p`（虽然 `doc.paragraphs` 通常已覆盖 SDT 内段落，但显式遍历确保无遗漏）

```python
def iter_all_paragraphs(doc):
    """遍历文档中所有位置的段落：body、表格、SDT、文本框"""
    nsmap = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

    # 1. body 直接段落
    for para in doc.paragraphs:
        yield para

    # 2. 所有表格单元格中的段落（doc.paragraphs 遍历不到）
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    yield para

    # 3. SDT 内容控件内的段落（显式遍历，兜底 python-docx 版本差异）
    body = doc.element.body
    for sdt in body.findall('.//w:sdt', nsmap):
        sdt_content = sdt.find('w:sdtContent', nsmap)
        if sdt_content is not None:
            for p in sdt_content.findall('w:p', nsmap):
                # 从 XML 元素构造 Paragraph 对象
                from docx.text.paragraph import Paragraph
                yield Paragraph(p, doc)
```

**章节定位流程中如何使用：**

```python
# 定位正文功能一级标题时，必须在全量段落中搜索
for para in iter_all_paragraphs(doc):
    if is_level1_heading(para) and is_function_chapter(para):
        # 找到了，para 可能在 body、table cell、或 SDT 中
        ...
```

禁止：

- 只遍历 `doc.paragraphs` 而忽略**表格内段落**（最常见遗漏）
- 只遍历 `doc.paragraphs` 而忽略 **SDT 内段落**
- 用 `element.itertext()` 全文匹配代替段落级遍历
- 用 `find_first` / `find_last` 文本搜索代替标题识别

## 20.2 删除范围（三区模型）

删除旧功能章节时，只能操作**动态功能章节区**（见 zone-engine.md），禁止跨越到另两个区域：

- **删除范围**：动态区起点 → 固定尾部区第一个一级标题之前（不含该标题段落本身）
- 删除该范围内的**所有** body 子元素（段落、表格、分页符等）

禁止删除：

- **固定前置章节区**的任何内容（封面、目录、1~3 章）
- **固定尾部章节区**的任何内容（成交转化Agent登录权限需求 及之后所有章节）
- 页眉页脚
- 任何 section break

禁止跨越固定前置区或固定尾部区的边界进行删除。

## 20.3 内容控件（SDT）保护规则

模板中很多段落可能被 `<w:sdt>`（Structured Document Tag）包裹，不限于封面和文档信息表——功能章节标题、固定章节标题、正文段落都可能出现在 SDT 内部。

SDT 结构：

```xml
<w:sdt>
  <w:sdtPr>...</w:sdtPr>        <!-- SDT 属性，禁止修改 -->
  <w:sdtContent>                 <!-- SDT 内容区 -->
    <w:p>...</w:p>               <!-- 实际段落在这里 -->
  </w:sdtContent>
</w:sdt>
```

**规则分为"读"和"写"两套：**

**读（定位/遍历时）**：
- 必须穿透 SDT 读取内部段落
- SDT 内部的段落和普通段落一视同仁，参与章节定位和样式识别
- 如果一级标题在 SDT 内部，它仍然被视为有效的一级标题
- 禁止因为段落被 SDT 包裹就跳过它

**写（删除/新增时）**：
- 禁止删除 `<w:sdtPr>` 元素
- 禁止破坏 SDT 的 `<w:sdt>` 包裹结构
- 如果删除一个 SDT 内部的段落，必须同时清理 SDT 框架或保留空 SDT（避免 `<w:sdtContent/>` 残留）
- 处理方式：删除整个 `<w:sdt>` 元素（包括其 `<w:sdtPr>` 和 `<w:sdtContent>`），或保留整个 SDT 完全不动
- 禁止只删除 `<w:sdtContent>` 内部的段落而保留空的 `<w:sdt>` 外壳

---

# 二十一、docx 安全编辑规则

## 21.1 基本操作规则

操作 docx 时：

必须：

- 使用 `shutil.copy2` 复制模板
- 先新增内容
- 再移动 XML
- 最后删除旧节点

新增段落必须：

先通过 `doc.add_paragraph()` 添加到文档末尾，再通过 XML 操作移动到目标位置。

禁止：

大规模使用 `insert_paragraph_before` 直接插入正文。因为可能导致样式污染、编号错乱、section 结构异常、XML 结构损坏。

## 21.2 插入锚点规则

新增内容不能随意插入。所有新功能章节必须插入到**动态功能章节区**内（见 zone-engine.md）。

具体锚点：固定尾部章节区第一个一级标题之前。

## 21.3 删除规则

删除元素：

必须：

先收集，后统一删除。

禁止：

边遍历边 remove。

## 21.4 样式使用规则

新增内容：

必须：

继承模板已有样式（使用 numbering-engine.md 输出的 style.name）。

禁止：

新建默认 Word 样式。

## 21.5 分节符（sectPr）保护规则（极其重要）

`<w:sectPr>` 是文档的节属性元素，包含页边距、页眉页脚引用、页码格式、分栏等核心配置。

`sectPr` 有三个常见位置：

1. **body 最后一个元素**（最常见，定义最后一节的属性）
2. **段落内部的 `<w:pPr>/<w:sectPr>`**（用于章节之间的分节符）
3. **`<w:std>` 内部**（SDT 内部的节属性）

处理规则：

1. 操作 body 子元素时，必须保证 `<w:sectPr>` 始终位于 body 的最后一个子元素位置
2. 如果在 body 末尾新增了段落，新增段落必须在 `<w:sectPr>` 之前（不能插入到 sectPr 之后）
3. 禁止创建新的 `<w:sectPr>` 子元素（`w:type`、`w:pgSz`、`w:pgMar` 等）
4. 禁止删除、修改、移动任何现有的 `<w:sectPr>` 元素（包括其子元素）

## 21.6 XML 命名空间处理规则

`w:` 命名空间在不同 docx 文件中可能使用不同的前缀或完整 URL。

操作 Word XML 时必须：

1. 先读取 Word 实际使用的 w 命名空间 URL
2. 使用 lxml 的 `nsmap` 参数动态获取命名空间映射
3. 注册命名空间后再使用 XPath
4. 不得硬编码命名空间 URL

## 21.7 关系文件（.rels）保护规则

删除图表、嵌入对象或外部链接的段落时，必须同步处理 `word/_rels/document.xml.rels`：

- 删除 no-target 关系（rId 不再被 document.xml 引用）
- 禁止残留悬空 rId 引用
- 禁止删除被其他段落引用的 rId

## 21.8 嵌入对象（OLE）保护规则

模板中嵌入的 Excel 图表、Visio 图等 OLE 对象（通常在 `word/embeddings/` 目录下），删除包含 OLE 对象的段落时必须：

- 如果 `w:object` 或 `w:OLEObject` 的 rId 不再被任何段落引用，在 rels 中删除对应关系
- 同时删除 `[Content_Types].xml` 中对应的 Part 声明
- 如果不确定是否还有其他引用 → 保留 rels 和 Content_Types 条目，仅删除段落

## 21.9 页码连续性保护规则

页码连续性由 `<w:sectPr>` 中的 `<w:pgNumType>` 控制。

删除或新增内容时：

1. 禁止在正文中插入新的 `<w:sectPr>` 导致页码重置
2. 禁止删除模板中已有的 `<w:sectPr>` 导致页码格式丢失
3. 如果模板中已有分节（如封面、目录、正文各一节），修改后仍必须保持原有分节结构

---

# 二十二、失败回滚规则

## 22.1 触发条件

任何以下情况发生时：

- XML 结构异常
- Word 无法打开（解压、lxml 解析失败）
- TOC 生成失败
- section 损坏
- 编号体系异常
- 样式丢失
- 输出文件无法正常打开

## 22.2 处理方式

放弃当前输出文件，保留原副本以便排查，报告具体错误原因及行号/元素名。

## 22.3 禁止

- 输出损坏的 docx 文件
- 静默失败（不报错但输出异常文件）
- 自动覆盖备份后重试

---

# 二十三、幂等性规则

## 核心定义

**幂等性**：对同一组输入（同一个模板 + 同一份需求表）执行 skill N 次，输出结果与执行 1 次完全一致。

不满足幂等性的典型症状：
- TOC 目录条目重复（旧 TOC 未清干净，新 TOC 叠加）
- 功能章节重复（动态区未全量替换，新章节 append 到旧章节后面）
- 编号漂移（Word auto-numbering 在已有编号基础上继续递增）

## 23.1 输入隔离

每次执行，**必须从原始模板**（`input/*PRD*.docx`）**复制**，**禁止使用上一次的输出文件作为模板**：

```python
# 正确：始终从原始模板出发
template_path = find_template("input/*PRD*.docx")
output_path = "output/新的需求规格说明书.docx"
shutil.copy2(template_path, output_path)  # 覆盖旧的 output

# 错误：在旧输出上增量修改
# doc = Document("output/旧的输出.docx")  ← 禁止
```

如果 `output/` 目录已存在同名文件，**直接覆盖**（或按 32.2 版本号后缀规则处理），不做增量编辑。

## 23.2 模板 vs 输出的混淆防护

当 `output/` 目录已存在之前的生成结果时，文件扫描规则（见 skill.md 规则一）可能误将 output 目录下的旧输出识别为模板。

**防御方式**：

1. 模板扫描**仅限 `input/` 目录**，不扫描 `output/`
2. 如果用户将旧输出放到 `input/` 目录下，检测其是否包含生成标记（如已存在与需求表一致的功能章节），若匹配则警告用户
3. 优先按文件命名匹配（`*PRD*.docx`），降低误匹配概率

## 23.3 动态区全量替换

动态功能章节区（见 zone-engine.md）**必须是全量替换**，不是增量编辑：

- 旧动态区 → **全部删除**
- 新动态区 → **全部重新生成**
- 不存在"保留部分旧章节 + 追加新章节"的模式

这确保了即使需求表内容完全不变，两次执行也不会产生叠加。

## 23.4 TOC 全量重建

目录（见 toc-engine.md）同样必须全量替换：

- 旧 TOC → **全部删除**（包括 TOC 域段落 + 目录标题段落 + 相关空行）
- 新 TOC → **全部重新生成**
- 不存在"保留旧 TOC + 插入新条目"的模式

## 23.5 编号重置

Word 自动编号体系在生成新章节后，必须确保编号从正确的起始值开始：

- 动态区第一个一级标题编号必须从 **4** 开始（因为固定前置章节占用了 1、2、3）
- 不能因为旧章节的编号残留导致新章节从 5、6、7 开始
- 如果模板的 numbering definition 在删除旧段落后无法自动重置，必须在 XML 层面重置 `w:numPr` 的起始计数

## 23.6 幂等性验证

生成完成后，可选执行自检：

```python
# 快速幂等性检查
def check_idempotency(doc):
    # 1. 检查 TOC field 数量（应恰好 1 个）
    toc_fields = count_toc_fields(doc)
    assert toc_fields == 1, f"TOC field 重复: {toc_fields} 个"

    # 2. 检查动态区一级标题数量（应等于需求表去重后的模块数）
    level1_chapters = get_dynamic_zone_chapters(doc)
    expected = len(deduplicated_modules)
    assert level1_chapters == expected, f"章节数不对: {level1_chapters} vs {expected}"

    # 3. 检查一级标题编号是否从 4 开始
    first_chapter_num = get_first_level1_number(doc, dynamic_zone_start)
    assert first_chapter_num == 4, f"起始编号漂移: {first_chapter_num}"
```

禁止：

- 在已有输出的 docx 上追加章节（append 模式）
- 用旧输出作为模板重跑
- 跳过 TOC 全量删除步骤
- 保留旧动态区任何内容

---

# 二十八、空白结构清理规则

生成完成后，必须清理：

- 连续空段落（连续 2 个以上空 `<w:p>` → 保留最多 1 个）
- 多余分页符（连续 2 个以上 `<w:br w:type="page"/>` → 保留 1 个）
- 孤立空标题（标题段落文本为空或仅含编号）
- 空白 section 页（整个 section 只有空行和分页符）

禁止生成大量空白页。

---

# 二十九、表格处理规则

本任务不要求从零创建新的 Word 表格样式。

必须先复制原模板 docx，并在副本中修改内容。

如需更新 1.2《功能清单》模板已有表格：

- 复用原表格结构
- 复用原表格样式
- 只允许增删行
- 只允许替换单元格文本

禁止：

- 新建默认 Word 表格
- 重新设计表格样式

---

# 三十一、图片与外部资源处理规则

## 31.1 模板图片保护

模板中的图片（`word/media/` 目录下的 .png/.jpg/.emf 等）必须完整保留在复制后的 docx 中。不删除任何模板图片。

## 31.2 新图片引用

如果需求表中有图片引用（如截图路径），按以下处理：

1. 在 `word/media/` 中添加新图片文件
2. 在 `word/_rels/document.xml.rels` 中添加对应关系
3. 在正文中使用 `w:drawing` 元素引用图片

如果需求表没有图片，界面UI图节只写文字描述。

## 31.3 超链接处理

- 模板中已有的超链接（`w:hyperlink`）保留不变
- 新增内容中的超链接使用 `python-docx` 的 `add_hyperlink` 或手动构建 `w:hyperlink` XML
- 禁止在纯文本中写入原始 URL（容易丢失超链接格式）
