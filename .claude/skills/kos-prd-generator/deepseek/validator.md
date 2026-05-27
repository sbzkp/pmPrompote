# 引擎：校验输出结果（Validator）

**触发时机**: skill.md 中写道"校验输出"时调用本文件。在所有内容生成完成后执行。

**输入**:
- 生成的 output docx 文件路径
- 需求分析表（用于核对功能模块数）
- 模板 docx（用于比对样式/结构）

**输出**:
- 逐项检查结果（通过 / 失败 + 具体问题描述）
- 全部通过 = 允许输出；任一失败 = 回滚

**关联引擎**:
- 所有引擎: 本文件校验所有引擎的输出是否正确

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
