# 引擎：管理 TOC 目录（TOC Engine）

**触发时机**: skill.md 中写道"删除旧目录、生成新目录"时调用本文件。

**输入**:
- 模板 docx 的 body XML
- 模板 TOC 机制（来自 numbering-engine.md 的检测结果：\o / \t / \f / 无）

**输出**:
- 旧 TOC 已删除（document.xml 中无残留 TOC field / toc 样式段落）
- 新 TOC 域已插入到正确锚点
- TOC 分页与模板一致

**关联引擎**:
- numbering-engine.md: 模板 TOC 机制检测（确定用 \o / \t / \f）
- word-engine.md: paragraph block 删除操作

---

# 十八、TOC 目录生成规则（必须遵守）

最终 docx 必须使用真正的 Word TOC 域字段生成目录。

禁止使用纯文本目录。

## 18.1 旧 TOC 识别与删除（两段式策略）

模板中的旧目录可能是两种形态：**真正的 Word TOC 域**（新版模板）或**纯文本 toc 样式段落**（旧版模板）。

删除时必须按以下优先级执行：

### 第一阶段：优先查找并删除 TOC 域

在 document.xml 中搜索 TOC 域结构：

```python
nsmap = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

# 找到所有 fldChar 元素
for p in body:
    fld_chars = p.findall('.//w:fldChar', nsmap)
    for fc in fld_chars:
        if fc.get('{http://...}fldCharType') == 'begin':
            # 检查该段落是否包含 TOC 指令
            instr = p.findall('.//w:instrText', nsmap)
            if instr and 'TOC' in instr[0].text:
                toc_begin_paragraph = p  # 记录 TOC 域起始段落

# 同理找到 fldCharType="end" 作为 TOC 域结束段落
```

如果找到 TOC 域，**必须删除包含该域字段的整个 paragraph block（即完整的 `<w:p>` 元素）**。

禁止只删除 field XML 子节点（fldChar / instrText），因为会残留 `<w:r>` 空壳：

```python
# 正确做法：删除整个 <w:p> paragraph block
body.remove(toc_begin_paragraph)  # 删除包含 begin 的整个 <w:p>，不留任何 <w:r>
# ... 删除 begin→end 之间的所有中间段落 ...
body.remove(toc_end_paragraph)    # 删除包含 end 的整个 <w:p>，不留任何 <w:r>

# 错误做法（严格禁止）：只删除字段子节点而保留段落容器
# p.remove(fldChar_begin)   ← 残留 <w:r> 空壳，Word 打开时报 XML 错误
# p.remove(instrText_elem)  ← 残留 <w:r> 空壳，目录区域出现乱码
# 总之：不能对一个 <w:p> 做"部分删除"，要么全留，要么全删
```

如果 TOC 域跨多个段落（begin 和 end 在不同段落中），删除 begin 段落、end 段落、以及它们之间的所有段落。

**关键风险：同一 `<w:p>` 段落内可能混有 TOC field 和其他 field**（如页码域 PAGE、日期域 DATE、文档属性域 DOCPROPERTY）。即使该段落中只有部分 `<w:r>` 属于 TOC field，也必须删除整个 `<w:p>` paragraph block——因为 TOC 区域内的段落不应包含非 TOC 内容。任何"只删 TOC field 节点、保留同段落其他 field 节点"的做法都会残留 `<w:r>` 残片，导致 Word 打开时出现 XML 结构错误或目录显示异常。如果确实存在混用，优先删段落，TOC 重建时再恢复非 TOC 内容。

### 第二阶段：兜底 — 无 TOC 域时才扫描 toc 样式

仅在文档中完全不存在 `<w:instrText>TOC` 指令时，才退回到样式扫描：

1. 从 body 第一个段落开始遍历
2. 识别段落样式名包含 `toc` 或 `TOC`（不区分大小写）的段落，收集到 list
3. **停止条件**：遇到第一个**同时满足以下三个条件**的段落时立即停止扫描：
   - 样式名不包含 `toc` / `TOC`
   - 不是"目录"标题段落
   - 段落文本非空
4. 批量删除收集到的 TOC 段落（不要边遍历边删）
5. 同时删除 TOC 区域前后的"目录"标题段落

### 删除后的清理

无论哪种方式删除旧 TOC 后，还必须：

- 删除残留的"目录"标题段落
- 删除 TOC 区域的连续空行

禁止：

- **跳过第一阶段直接扫描 toc 样式**（这是过去最大的炸点——正文中可能存在 toc1 样式段落）
- 仅通过"目录"两个字定位 TOC

## 18.2 TOC 域插入位置

TOC 域插入的精确锚点：

1. 在"目录"章节标题段落之后
2. 在 1.1 *需求背景 或 文档信息表 段落之前
3. 如果无法判断，在主体内容第一个一级标题（非 TOC 段落）之前插入

定位伪代码：

```python
# 找到 "目录" 标题段落之后的第一个段落
for para in body:
    if "目录" in para.text and is_toc_title_style(para.style.name):
        insert_after = para  # 在此之后插入
        break
# 如果没找到 "目录" 标题，在第一个 toc 样式段落的位置插入
```

## 18.3 TOC 域生成（根据模板机制选择开关）

生成新 TOC 域时，**必须根据模板 TOC 机制**选择对应的域开关，不可一律使用 `\o "1-3"`。

模板 TOC 机制由 numbering-engine.md 检测，结果有三种：Outline Level / 自定义样式 / TC Field。

**基础 XML 框架（四段结构，所有机制通用）：**

```xml
<w:p>
  <w:r>
    <w:fldChar w:fldCharType="begin"/>
  </w:r>
  <w:r>
    <w:instrText xml:space="preserve"> TOC <具体开关见下表> </w:instrText>
  </w:r>
  <w:r>
    <w:fldChar w:fldCharType="separate"/>
  </w:r>
  <w:r>
    <w:t>（请在 Word 中右键点击此处，选择"更新域"→"更新整个目录"以生成目录）</w:t>
  </w:r>
  <w:r>
    <w:fldChar w:fldCharType="end"/>
  </w:r>
</w:p>
```

**开关选择表：**

| 模板机制 | TOC 开关 | 说明 |
|----------|----------|------|
| Outline Level | `TOC \o "1-3" \h \z \u` | 抓取 Outline Level 1-3；确保样式含 `w:outlineLvl` |
| 自定义样式 | `TOC \t "样式1,1,样式2,2,样式3,3" \h \z \u` | 将模板的标题样式名代入 `\t` 参数（样式名,级别） |
| TC Field | `TOC \f \h \z \u` | 需在每个正文标题段落后插入 TC field：`{ TC "标题文本" \l N }` |
| 无旧 TOC（纯文本） | `TOC \o "1-3" \h \z \u` | 默认使用 outline level，检查并补充 `w:outlineLvl` |

通用开关：
- `\h`：生成超链接（Ctrl+Click 跳转）
- `\z`：隐藏 Tab 和页码的引导线（如在线布局视图）
- `\u`：使用段落的直接格式而非样式

**禁止：**
- 不检测模板机制就硬编码 `TOC \o "1-3"`
- 将 TC Field 模板强行改为 outline level 模板
- 将样式驱动 TOC 强行改为 outline level TOC

## 18.4 TOC 域生成后验证

生成 docx 后，验证 TOC 域结构完整：

1. 解压 docx
2. 在 document.xml 中确认存在：
   - `<w:fldChar w:fldCharType="begin"/>` — TOC 开始
   - `<w:instrText ...> TOC <开关> </w:instrText>` — TOC 指令（开关必须与模板原有机制一致）
   - `<w:fldChar w:fldCharType="separate"/>` — 分隔符
   - `<w:fldChar w:fldCharType="end"/>` — TOC 结束
3. 四段缺一不可
4. 确认 TOC 开关与模板原有机制一致（不应从 `\t` 变成 `\o` 或反之）

此外必须在 settings.xml 中设置打开时自动更新域：

```xml
<w:updateFields w:val="true"/>
```

## 18.5 TOC 分页规则

**禁止强制插入分页符。** 是否分页由模板原有结构决定，不由 AI 决定。

### 检测模板原有分页

在删除旧 TOC 之前，先检测模板中 TOC 区域与正文第一个段落之间是否已有分页符：

```python
def template_has_toc_page_break(body, toc_end_index):
    """检测模板中 TOC 和正文之间是否有分页符"""
    for i in range(toc_end_index + 1, len(body)):
        p = body[i]
        # 跳过空段落
        if p.text.strip() == '':
            # 检查空段落中是否包含分页符
            br = p.findall('.//w:br', nsmap)
            for b in br:
                if b.get('{http://...}type') == 'page':
                    return True
            continue
        # 遇到第一个非空段落，停止搜索
        break
    return False
```

或在旧 TOC 域最后一个段落的 XML 中直接检测 `<w:br w:type="page"/>`。

### 分页处理策略

| 模板原有状态 | 处理方式 |
|---|---|
| TOC 与正文之间**已有**分页符 | 在新 TOC 域后保留/重新插入分页符 |
| TOC 与正文之间**无**分页符 | **不插入**分页符，正文紧接 TOC |

禁止：

- 在模板未分页时强插分页符（破坏模板原有布局）
- 删除模板已有的 TOC 分页结构（如果模板有，必须保留）

---

# 十九、TOC 样式继承规则（必须遵守）

生成的新 TOC 必须继承模板原有 TOC 样式。

包括：

- TOC1 / TOC2 / TOC3 各级样式
- 点线样式
- 页码右对齐
- 目录缩进
- 字体 / 字号 / 加粗
- 行距 / 段间距

禁止：

- 使用 Word 默认 TOC 样式覆盖模板
- 出现默认蓝色超链接目录
- 点线丢失
- 页码错位
- 缩进错乱
