# word-engine.md

## 输入/输出契约（新增）

输入：

- 复制后的模板 docx
- Word body、tables、SDT、rels、styles.xml、numbering.xml、settings.xml
- 来自 `zone-engine.md` 的动态区边界
- 来自 `numbering-engine.md` 的编号绑定要求
- 来自 `toc-engine.md` 的 TOC 处理要求

输出：

- 模板元数据
- 安全编辑后的 docx XML 结构
- 被保护的 SDT / sectPr / rels / OLE 资源状态
- 可供 `validator.md` 校验的中间结果

使用时机：

- 提取模板元数据时
- 定位章节标题时
- 新增、移动、删除 Word XML 节点时
- 保护 Word 内部结构时

依赖文件：

- `zone-engine.md`
- `toc-engine.md`
- `numbering-engine.md`
- `validator.md`

以下规则来自原 `SKILL2(7).md`，只做分文件迁移。

---
# 十七、标题样式识别与模板元数据提取规则

## 17.1 标题样式动态读取

禁止写死具体样式名：

- Heading 1
- 新标题1
- 标题 1

必须动态读取模板已有标题样式。

读取方式：

1. 遍历模板正文段落，找到一级章节标题
2. 读取 `para.style.name` 获取模板实际使用的一级标题样式名
3. 同理获取二级、三级、四级标题样式名
4. 新增正文时统一使用这些动态获取的样式名

## 17.2 模板元数据提取清单（必须逐项提取）

在复制模板后、修改内容前，必须先提取以下元数据：

| 提取项 | 来源 | 用途 |
|--------|------|------|
| 一级标题样式名 | `para.style.name`（正文中第一个一级标题） | 新增一级功能章节 |
| 二级标题样式名 | 功能章节中第一个二级标题的 style.name | 新增固定结构（4.1/4.2...） |
| 三级标题样式名 | 功能章节中第一个三级标题的 style.name | 新增页面/策略子目录 |
| 四级标题样式名 | 功能章节中第一个四级标题的 style.name | 新增页面固定结构 |
| 正文段落样式名 | 功能章节中普通说明段落的 style.name | 新增正文内容 |
| 表格样式名 | 功能章节中第一个表格的 style.name | 新增功能细项表格、基表 |
| 表格样式名（fallback 1） | body 中任意表格的 style.name | 功能章节无表格时使用 |
| 表格样式名（fallback 2） | styles.xml 中包含 "Table" 或 "Grid" 的 styleId | 上述都不存在时使用 "Table Grid" |
| TOC 域开关 | document.xml 中已有 `<w:instrText>` 内的完整 TOC 指令 | 识别模板 TOC 机制（`\o` / `\t` / `\f`），决定新 TOC 生成方式 |
| TOC1 样式名 | styles.xml 中包含 "TOC" 或 "toc" 的 styleId | 重建 TOC 一级条目 |
| TOC2 样式名 | 同上，用于二级缩进 | 重建 TOC 二级条目 |
| TOC3 样式名 | 同上，用于三级缩进 | 重建 TOC 三级条目 |
| 编号定义列表 | numbering.xml 中所有 abstractNum 和 num | 如需用自动编号 |
| 分节符数量 | body 中 `w:sectPr` 的数量和位置 | 保护节属性 |
| 页眉页脚引用 | sectPr 中 headerReference/footerReference | 保护页眉页脚 |
| 页面尺寸 | sectPr 中 pgSz 的 w 和 h 属性 | 保护页边距 |

## 17.3 标题样式与 TOC 机制检测规则

**关键原则：优先复用模板原有的 TOC 机制，不强行改变模板体系。**

Word 模板生成 TOC 有三种常见机制：

| 机制 | TOC 域开关 | 原理 | 检测方式 |
|------|-----------|------|----------|
| Outline Level | `TOC \o "1-3"` | 抓取样式中定义了 `w:outlineLvl` 的段落 | styles.xml 中标题样式含 `w:outlineLvl` |
| TC Field | `TOC \f` 或 `TOC \c` | 抓取文中显式插入的 TC 标记字段 | document.xml 中存在 `<w:instrText> TC` 段落 |
| 自定义样式 | `TOC \t "样式1,1,样式2,2"` | 抓取指定样式名的段落（不依赖 outline level） | TOC 域中存在 `\t` 开关 |

**检测顺序（在提取模板元数据时执行）：**

1. 解压模板 docx，在 document.xml 中搜索已有的 `<w:instrText>` 中的 TOC 指令
2. 如果找到 TOC 域，读取其完整开关，识别模板使用的 TOC 机制
3. 根据检测结果决定新 TOC 的生成方式：

| 检测结果 | 处理方式 |
|----------|----------|
| 已有 `TOC \o` | 使用 outline level 机制。读取标题样式的 outlineLvl，缺失则补充 |
| 已有 `TOC \t` | 使用样式驱动机制。新 TOC 复用相同的 `\t "样式名,级别"` 参数 |
| 已有 `TOC \f` / `\c` | 使用 TC field 机制。新 TOC 复用相同开关，并在每个正文标题段落后插入 TC field |
| 无任何 TOC 域（纯文本目录） | 默认使用 `TOC \o "1-3"`，检查并补充标题样式的 outlineLvl |

**仅在使用 outline level 机制时才执行以下规则：**

如果模板使用 `TOC \o`，则必须确认：
- 一级标题样式 → outlineLvl = 0
- 二级标题样式 → outlineLvl = 1
- 三级标题样式 → outlineLvl = 2
- 四级标题样式 → outlineLvl = 3（如不在 TOC 范围内则无所谓）

如果模板样式的 outlineLvl 缺失且模板使用 `\o` 机制，在 styles.xml 中补充：

```xml
<w:style w:styleId="新标题1">
  ...
  <w:pPr>
    <w:outlineLvl w:val="0"/>
  </w:pPr>
</w:style>
```

**禁止：**

- 模板使用 TC field 或样式驱动 TOC 时，强行改为 `TOC \o` 或强行补充 outlineLvl
- 不检测模板已有 TOC 机制就直接使用 `TOC \o "1-3"`

## 17.4 样式名兼容策略

如果 `para.style.name` 返回的名称与预期不符：

1. 遍历模板中所有 `style.name` 值，按包含关键词匹配：
   - 一级标题候选：包含 `标题 1` / `Heading 1` / `标题1` / `新标题1`
   - 二级标题候选：包含 `标题 2` / `Heading 2` / `标题2` / `新标题2`
   - 三级标题候选：包含 `标题 3` / `Heading 3` / `标题3` / `新标题3` / `Sub Heading` / `zSub`
   - 四级标题候选：包含 `标题 4` / `Heading 4` / `标题4` / `新标题4`
2. 如果关键词匹配失败，取模板正文中第一个非 TOC 区域的段落，按字号从大到小排序推断标题层级
3. 标题样式兜底：如果以上都失败，使用 Word 标准样式名 `Heading 1` / `Heading 2` / `Heading 3` 并手动设置 outline level

## 17.5 模板样式完整性验证

在生成新内容前，必须验证以下样式在 styles.xml 中存在：

- TOC1, TOC2, TOC3（TOC 样式）
- 至少一个一级标题样式

如果 TOC 样式缺失：
1. 从模板现有样式中找到最接近的替代（如 "toc 1" → TOC1）
2. 如果完全没有，使用 Word 默认 TOC 样式定义创建

---

## 20.1 定位规则

定位正文功能章节时，禁止仅通过文本搜索。

因为 TOC 条目、正文标题、正文引用段落可能包含相同文本。

必须同时满足三个条件：

1. 段落属于正文一级标题样式（通过规则十七动态获取的 style.name）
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

### 读（定位 / 识别）—— 允许穿透 SDT

定位章节标题时，**必须穿透 SDT 容器**读取内部段落的属性：

- `para.style.name` —— 即使是 `<w:sdt>/w:sdtContent/w:p`，python-docx 仍可正确返回样式名
- Outline Level —— SDT 内部段落的样式同样包含 `w:outlineLvl`
- 编号 —— SDT 内部段落同样有 `w:numPr`

如果跳过 SDT，会导致：
- 无法找到被 SDT 包裹的功能章节标题（如编号为 4 的一级标题）
- 动态区边界定位失败
- 误判为"旧功能章节不存在"而跳过删除

**定位时的遍历逻辑：**

```python
for para in doc.paragraphs:  # python-docx 会穿透 SDT
    if para.style.name == level1_style:
        # SDT 内部的段落也能到达这里
        # 正常检查 outline level 和编号
```

### 写（删除 / 修改）—— 绝对禁止破坏 SDT 容器

- 删除旧章节时，如果某个段落属于 SDT 内容，只删除 `<w:sdtContent>` 内部的 `<w:p>` 元素，**绝不删除 `<w:sdt>` 容器本身**
- 如果整个 SDT 都在动态区内需要删除，优先解包 SDT（提取 `<w:sdtContent>` 内的段落，删除 `<w:sdt>` 包装），而不是直接删除 SDT
- 新增内容时，新段落**禁止**插入到已有 SDT 内部
- 如果必须修改 SDT 内容（如版本号），只修改 `<w:sdtContent>` 内部的 `<w:t>` 文本，不修改 `<w:sdtPr>` 属性

---

# 二十一、docx 安全编辑规则

## 21.1 基本操作规则

操作 docx 时必须：

- 使用 `shutil.copy2` 复制模板，保留所有样式和二进制资源
- 先新增内容到文档末尾
- 再通过 XML 操作（`addprevious`）移动到正文中间
- 最后删除旧节点

## 21.3 删除规则

删除元素时：

必须**先收集所有待删元素到 list，再逐个 remove**。

禁止在遍历 `list(body)` 时原地 remove。

## 21.4 样式使用规则

新增内容时：

必须使用模板已有样式（通过规则十七动态获取的 style.name）。

禁止新建默认 Word 样式。

## 21.5 分节符（sectPr）保护规则（极其重要）

**body 末尾的 `<w:sectPr>` 元素包含了整份文档的页边距、页眉页脚引用、页面尺寸等关键属性。**

如果最后一个功能章节恰好是 body 的最后一个子元素（在 sectPr 之前），删除它时必须：

1. 在删除前，确认 `<w:sectPr>` 不是目标元素的子元素
2. 如果 sectPr 是 body 的直接子元素（python-docx 中 `body._element[-1]` 可能包含 sectPr），删除其他元素时不能影响它
3. 如果必须删除 sectPr 前面的元素：
   ```python
   sectPr = body._element.find('.//w:sectPr', namespaces)
   if sectPr is not None:
       # 保存 sectPr 的父元素引用
       parent = sectPr.getparent()
       # 先删除目标元素
       for elem in to_remove:
           if sectPr not in elem.iterancestors():
               elem.getparent().remove(elem)
   ```

**严禁** `body._element.clear()` 或任何可能删除 sectPr 的操作。

## 21.6 XML 命名空间处理规则

python-docx 内部使用 lxml，操作 XML 时必须正确声明命名空间。

标准命名空间映射：

```python
nsmap = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
}
```

规则：

- 使用 `findall()` / `find()` 时，必须传入 `nsmap`
- XPath 表达式使用 `w:` 前缀，如 `'.//w:p'` / `'.//w:t'`
- 不要假设 python-docx 已自动注册 namespace（部分版本不会）
- 创建新 XML 元素时，使用 `OxmlElement('w:p')` 或 `lxml.etree.SubElement(parent, '{http://...}p')`，不建议手动拼接 namespace URI

## 21.7 关系文件（.rels）保护规则

docx 是一个 ZIP 包。模板中的图片、OLE 对象等通过 `word/_rels/document.xml.rels` 关联。

- 删除段落时，不能删除段落中 `wp:inline/a:graphic` 引用的图片对应的 rels 条目（如果没有其他段落引用该图片）
- 更安全的做法：不手动删除 rels 条目，让 Word 在下次保存时自动清理孤儿资源
- 新增图片时，必须在 rels 中添加对应条目

## 21.8 嵌入对象（OLE）保护规则

模板可能包含 Excel 图表（`w:object` 元素 + `oleObject` 关系）。

- 新旧内容之间的 OLE 对象必须完整保留
- 如果 OLE 对象在要删除的功能章节中，必须检查其对应的 `rId` 是否被其他章节引用
- 不确定时保留而不删除

## 21.9 页码连续性保护规则

禁止任何操作导致以下情况：

- 页码从 1 重新开始
- 页眉消失或错位
- 页脚消失或错位
- section 结构损坏（新增、删除、修改 section break）
- TOC 页码与实际正文页码不一致

保护方式：

1. 在删除或新增章节前后，验证 `w:sectPr` 中的 `pgNumType` 不变
2. 验证 `headerReference` / `footerReference` 的 `r:id` 属性不变
3. 如果模板的 section break 结构必须保留，不要操作跨 section 的段落范围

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

---
