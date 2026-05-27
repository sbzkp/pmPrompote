# validator.md

## 输入/输出契约（新增）

输入：

- 生成后的 docx
- 需求分析表去重后的功能模块列表
- `zone-engine.md` 输出的三区边界
- `toc-engine.md` 输出的 TOC 结果
- `numbering-engine.md` 输出的编号结果
- `word-engine.md` 输出的 XML 编辑结果

输出：

- 校验通过/失败结果
- 失败原因
- 是否触发回滚
- 最终可输出 docx 文件

使用时机：

- 生成完成后
- 输出文件前
- 发生 XML / TOC / 编号 / section 异常时

依赖文件：

- `skill.md`
- `zone-engine.md`
- `toc-engine.md`
- `numbering-engine.md`
- `word-engine.md`

以下规则来自原 `SKILL2(7).md`，只做分文件迁移。

---
# 二十二、失败回滚规则

## 22.1 触发条件

以下任一情况发生时，必须停止生成并放弃输出：

- XML 结构异常或操作抛出异常
- 生成的 docx 无法用 Word 正常打开
- TOC 域生成失败
- section / sectPr 损坏
- 编号体系异常（编号跳级、重复、错乱）
- 样式丢失或错乱
- 验证清单中任何结构性检查失败

## 22.2 处理方式

```python
# 不输出损坏文件
# 保留原副本（output_path 的当前状态）以便排查
# 报告错误原因
raise RuntimeError("PRD generation failed: " + reason)
```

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

当 `output/` 目录已存在之前的生成结果时，文件扫描规则（见规则一）可能误将 output 目录下的旧输出识别为模板。

**防御方式**：

1. 模板扫描**仅限 `input/` 目录**，不扫描 `output/`
2. 如果用户将旧输出放到 `input/` 目录下，检测其是否包含生成标记（如已存在与需求表一致的功能章节），若匹配则警告用户
3. 优先按文件命名匹配（`*PRD*.docx`），降低误匹配概率

## 23.3 动态区全量替换

动态功能章节区（见规则六）**必须是全量替换**，不是增量编辑：

- 旧动态区 → **全部删除**
- 新动态区 → **全部重新生成**
- 不存在"保留部分旧章节 + 追加新章节"的模式

这确保了即使需求表内容完全不变，两次执行也不会产生叠加。

## 23.4 TOC 全量重建

目录（见规则十八）同样必须全量替换：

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
# 二十七、空章节与占位策略

当固定结构节没有对应数据时，按以下策略生成占位内容：

| PRD 节 | 无数据时的处理 | 原因 |
|--------|---------------|------|
| X.1 *功能描述 | **不可为空**，至少写一段基于功能名称的概述 | 这是章节的核心内容 |
| X.2 功能细项 | 插入空表格（仅表头 + 一行"待补充"） | 保持结构完整 |
| X.3 触发 | 写 "进入页面时自动触发"（默认值） | 基础触发描述 |
| X.4 界面 | **不可为空**，至少有一个子目录（功能名称） | 需求表的功能名称决定了子目录 |
| X.4.X.1 界面UI图 | 写 "待补充 UI 设计稿" | 等 UI 设计确认后补充 |
| X.4.X.2 表格 | 写 "待补充" | — |
| X.4.X.3 用户行为分析 | 写 "待补充" | — |
| X.4.X.4 互联网搜索需求 | 写 "待补充" | — |
| X.5 计算公式和案例 | 写 "暂无" | 可能真的没有公式 |
| X.6.1 基础数据 | 写 "待补充" | — |
| X.6.2 业务规则 | 写 "待补充" | — |
| X.6.3 样张模板 | 写 "待补充" | 通常是截图占位 |

禁止：

- 空段落（会导致 Word 显示为空白块）
- 删除无数据的节（必须保留结构）
- 同一个模块中部分节有数据、部分节空（风格不统一）

---
# 二十八、空白结构清理规则

生成完成后，必须检测并清理以下残留：

- 连续空段落（≥3 个连续空白段落 → 保留 1 个）
- 多余分页符（≥2 个连续分页符 → 保留 1 个）
- 孤立空标题（有标题样式但文本为空的段落 → 删除）
- 空白 section 页（整页只有一个分页符的 → 删除该分页符）
- 旧章节删除后遗留的空白段落

禁止：

- 生成后文档包含明显的大段空白区域
- 清理时误删有效内容段落

---
# 三十、输出验证清单（必须逐项校验）

## 30.1 结构检查

- [ ] 封面正常
- [ ] 文档信息表正常
- [ ] 版本记录正常
- [ ] TOC 条目与正文章节一一对应
- [ ] TOC 页码正常
- [ ] 正文无旧模块残留（无对应需求的旧章节已全部删除）
- [ ] 无空章节
- [ ] 无重复章节
- [ ] 三区完整：固定前置区未动、动态区已替换、固定尾部区编号已后移且结构完好
- [ ] 功能清单表格行数 = 去重后的功能模块数
- [ ] 每个功能模块的固定子节完整（功能描述 → 基表 共 6 项）
- [ ] 每个功能名称下的四级节完整（界面UI图 → 互联网搜索需求 共 4 项）
- [ ] 模块间分页符正确（如模板要求）
- [ ] TOC 与正文之间的分页与模板一致（模板有则保留，模板无则不插）
- [ ] 无残留空白段落/分页符/空标题

## 30.2 样式检查

- [ ] 正文标题使用正确样式（动态读取的一级/二级/三级/四级标题样式）
- [ ] TOC 样式正确（TOC1/TOC2/TOC3 继承模板）
- [ ] 每个标题样式在 styles.xml 中包含 `w:outlineLvl`
- [ ] TOC 域结构完整（fldChar begin → instrText → separate → end）
- [ ] 标题编号来自 Word numbering（无手写编号）

## 30.3 完整性检查

- [ ] 文档可正常用 Word 打开
- [ ] Word 无修复提示
- [ ] 无 XML 损坏
- [ ] sectPr 存在且页面尺寸/页边距不变
- [ ] SDT 内容控件完整
- [ ] OLE 嵌入对象完整（如图表）
- [ ] 页眉页脚正常
- [ ] 页码连续无重置
- [ ] `w:updateFields` 在 settings.xml 中设置为 true

## 30.4 XML 损坏检测方法

验证 docx XML 完整性：

```python
import zipfile
from lxml import etree

def validate_docx_xml(docx_path):
    """验证 docx 内部 XML 是否可解析"""
    with zipfile.ZipFile(docx_path, 'r') as z:
        xml_files = [f for f in z.namelist() if f.endswith('.xml')]
        for f in xml_files:
            try:
                etree.fromstring(z.read(f))
            except etree.XMLSyntaxError as e:
                raise RuntimeError(f"XML 损坏: {f} - {e}")
```

---
