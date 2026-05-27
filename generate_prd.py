#!/usr/bin/env python3
"""
PRD Generator: generates a new 需求规格说明书 based on 需求.xlsx + 历史PRD.docx template.
"""
import shutil
import os
import re
from datetime import date
from lxml import etree
import openpyxl

# ── Config ──────────────────────────────────────────────
TEMPLATE = 'input/历史PRD.docx'
DEMAND = 'input/需求.xlsx'
OUTPUT_DIR = 'output'
OUTPUT_FILE = 'output/新的需求规格说明书.docx'

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

# ── Step 0: Parse demand table ──────────────────────────
def parse_demand():
    wb = openpyxl.load_workbook(DEMAND, data_only=True)
    ws = wb['Sheet1']
    rows = list(ws.iter_rows(min_row=3, values_only=True))
    headers = [str(c) if c else '' for c in rows[0]]

    col_map = {}
    for i, h in enumerate(headers):
        if '板块' in h: col_map['板块'] = i
        elif '功能模块' in h or '模块名称' in h: col_map['功能模块'] = i
        elif '功能名称' in h or '功能点' in h: col_map['功能名称'] = i
        elif '功能描述' in h or '说明' in h or '详细描述' in h: col_map['功能描述'] = i
        elif '业务描述' in h: col_map['业务描述'] = i
        elif '优先级' in h: col_map['优先级'] = i
        elif '备注' in h: col_map['备注'] = i
        elif '指标规则说明' in h: col_map['指标规则说明'] = i
        elif '模块类型' in h: col_map['模块类型'] = i

    modules = {}
    for row in rows[1:]:
        if not row or all(c is None or str(c).strip() == '' for c in row):
            continue
        mod_name = str(row[col_map['功能模块']]).strip() if col_map.get('功能模块') is not None and row[col_map['功能模块']] else ''
        feat_name = str(row[col_map['功能名称']]).strip() if col_map.get('功能名称') is not None and row[col_map['功能名称']] else ''
        feat_desc = str(row[col_map['功能描述']]).strip() if col_map.get('功能描述') is not None and row[col_map['功能描述']] else ''
        biz_desc = str(row[col_map['业务描述']]).strip() if col_map.get('业务描述') is not None and row[col_map['业务描述']] else ''
        priority = str(row[col_map['优先级']]).strip() if col_map.get('优先级') is not None and row[col_map['优先级']] else ''
        remark = str(row[col_map['备注']]).strip() if col_map.get('备注') is not None and row[col_map['备注']] else ''
        metric_rules = str(row[col_map['指标规则说明']]).strip() if col_map.get('指标规则说明') is not None and row[col_map['指标规则说明']] else ''
        bu = str(row[col_map['板块']]).strip() if col_map.get('板块') is not None and row[col_map['板块']] else ''

        if not mod_name or not feat_name:
            continue

        if mod_name not in modules:
            modules[mod_name] = {'features': [], 'board': bu}
        modules[mod_name]['features'].append({
            'name': feat_name, 'desc': feat_desc, 'biz_desc': biz_desc,
            'priority': priority, 'remark': remark, 'metric_rules': metric_rules,
        })
    return modules

# ── Step 1: Copy template ───────────────────────────────
def copy_template():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    out_path = OUTPUT_FILE
    base = 'output/新的需求规格说明书'
    if os.path.exists(out_path):
        v = 2
        while os.path.exists(f'{base}_v{v}.docx'):
            v += 1
        out_path = f'{base}_v{v}.docx' if v <= 9 else f'{base}_{date.today().strftime("%Y%m%d")}.docx'
    shutil.copy2(TEMPLATE, out_path)
    return out_path

# ── Style name lookup ───────────────────────────────────
def build_style_map(docx_path):
    """Return dict mapping styleId → styleName."""
    import zipfile
    style_map = {}
    with zipfile.ZipFile(docx_path, 'r') as z:
        styles_xml = etree.fromstring(z.read('word/styles.xml'))
        for style in styles_xml.findall(f'.//{{{W}}}style'):
            style_id = style.get(f'{{{W}}}styleId')
            name_elem = style.find(f'{{{W}}}name')
            style_name = name_elem.get(f'{{{W}}}val') if name_elem is not None else ''
            if style_id:
                style_map[style_id] = style_name
    return style_map

def get_style_name(el, style_map):
    """Get resolved style name for a paragraph element."""
    pPr = el.find(f'{{{W}}}pPr')
    if pPr is not None:
        pStyle = pPr.find(f'{{{W}}}pStyle')
        if pStyle is not None:
            sid = pStyle.get(f'{{{W}}}val', '')
            return style_map.get(sid, sid)
    return ''

def get_text(el):
    return ''.join(el.itertext()).strip()

# ── Build paragraph XML ─────────────────────────────────
def make_para(text, style_name, style_map_rev=None, bold=False, num_id=None, ilvl=None, outline_lvl=None):
    """Create a w:p element. style_map_rev maps name→id for writing."""
    p = etree.Element(f'{{{W}}}p')
    pPr = etree.SubElement(p, f'{{{W}}}pPr')

    if style_name and style_map_rev:
        sid = style_map_rev.get(style_name, style_name)
        pStyle = etree.SubElement(pPr, f'{{{W}}}pStyle')
        pStyle.set(f'{{{W}}}val', sid)

    if num_id is not None:
        numPr = etree.SubElement(pPr, f'{{{W}}}numPr')
        nid = etree.SubElement(numPr, f'{{{W}}}numId')
        nid.set(f'{{{W}}}val', str(num_id))
        lvl = etree.SubElement(numPr, f'{{{W}}}ilvl')
        lvl.set(f'{{{W}}}val', str(ilvl))
    if outline_lvl is not None:
        ol = etree.SubElement(pPr, f'{{{W}}}outlineLvl')
        ol.set(f'{{{W}}}val', str(outline_lvl))

    if bold:
        b = etree.SubElement(etree.SubElement(pPr, f'{{{W}}}rPr'), f'{{{W}}}b')

    r = etree.SubElement(p, f'{{{W}}}r')
    if bold:
        etree.SubElement(etree.SubElement(r, f'{{{W}}}rPr'), f'{{{W}}}b')
    t = etree.SubElement(r, f'{{{W}}}t')
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t.text = text
    return p

def make_empty_para():
    return etree.Element(f'{{{W}}}p')

def make_bold_para(text, style_name, style_map_rev):
    return make_para(text, style_name, style_map_rev, bold=True)

# ── TOC field ───────────────────────────────────────────
def make_toc_field():
    p = etree.Element(f'{{{W}}}p')
    r1 = etree.SubElement(p, f'{{{W}}}r')
    fc1 = etree.SubElement(r1, f'{{{W}}}fldChar')
    fc1.set(f'{{{W}}}fldCharType', 'begin')

    r2 = etree.SubElement(p, f'{{{W}}}r')
    it = etree.SubElement(r2, f'{{{W}}}instrText')
    it.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    it.text = ' TOC \\o "1-3" \\h \\z \\u '

    r3 = etree.SubElement(p, f'{{{W}}}r')
    fc2 = etree.SubElement(r3, f'{{{W}}}fldChar')
    fc2.set(f'{{{W}}}fldCharType', 'separate')

    r4 = etree.SubElement(p, f'{{{W}}}r')
    t = etree.SubElement(r4, f'{{{W}}}t')
    t.text = '（请在 Word 中右键点击此处，选择"更新域"→"更新整个目录"以生成目录）'

    r5 = etree.SubElement(p, f'{{{W}}}r')
    fc3 = etree.SubElement(r5, f'{{{W}}}fldChar')
    fc3.set(f'{{{W}}}fldCharType', 'end')
    return p

# ── Feature content generation ──────────────────────────
def generate_feature_sections(modules, style_map_rev):
    """Generate XML elements for all feature chapters."""
    elements = []

    for mod_name in list(modules.keys()):
        mod = modules[mod_name]
        features = mod['features']

        # Chapter title
        elements.append(make_para(mod_name, '新标题1', style_map_rev))

        # X.1 功能描述
        elements.append(make_para('*功能描述', '新标题2', style_map_rev))
        desc_text = f'会话监控页提供{len(features)}项核心功能：' + '、'.join([f['name'] for f in features]) + '，为KOS提供从客户进入到成交转化的全链路监控与经营决策支持。'
        elements.append(make_para(desc_text, '新正文', style_map_rev))

        # X.2 功能细项
        elements.append(make_para('功能细项', '新标题2', style_map_rev))
        for fi, f in enumerate(features, 1):
            biz = f['biz_desc'] if f['biz_desc'] else summarize(f['desc'])
            elements.append(make_para(f'{fi}. {f["name"]}：{biz}', '新正文', style_map_rev))

        # X.3 触发
        elements.append(make_para('触发', '新标题2', style_map_rev))
        elements.append(make_para('进入会话监控页时自动触发加载。各子功能触发条件详见各功能描述。', '新正文', style_map_rev))

        # X.4 界面
        elements.append(make_para('界面', '新标题2', style_map_rev))

        for fi, f in enumerate(features):
            # X.4.X
            elements.append(make_para(f['name'], '新标题3', style_map_rev))

            # X.4.X.1 界面UI图
            elements.append(make_para('界面UI图', '新标题3', style_map_rev, num_id=7, ilvl=3, outline_lvl=3))
            for line in extract_ui(f):
                elements.append(make_para(line, '新正文', style_map_rev))

            # X.4.X.2 表格
            elements.append(make_para('表格', '新标题3', style_map_rev, num_id=7, ilvl=3, outline_lvl=3))
            elements.append(make_para('待补充', '新正文', style_map_rev))

            # X.4.X.3 用户行为分析
            elements.append(make_para('用户行为分析', '新标题3', style_map_rev, num_id=7, ilvl=3, outline_lvl=3))
            elements.append(make_para('待补充', '新正文', style_map_rev))

            # X.4.X.4 互联网搜索需求
            elements.append(make_para('互联网搜索需求', '新标题3', style_map_rev, num_id=7, ilvl=3, outline_lvl=3))
            elements.append(make_para('待补充', '新正文', style_map_rev))

        # X.5 计算公式和案例
        elements.append(make_para('计算公式和案例', '新标题2', style_map_rev))
        calcs = extract_calculations(modules, mod_name)
        for c in calcs:
            elements.append(make_para(c, '新正文', style_map_rev))

        # X.6 基表
        elements.append(make_para('基表', '新标题2', style_map_rev))

        elements.append(make_para('基础数据', '新标题3', style_map_rev))
        base = extract_base_data(modules, mod_name)
        for b in base:
            elements.append(make_para(b, '新正文', style_map_rev))

        elements.append(make_para('业务规则', '新标题3', style_map_rev))
        rules = extract_biz_rules(modules, mod_name)
        for r in rules:
            elements.append(make_para(r, '新正文', style_map_rev))

        elements.append(make_para('样张模板', '新标题3', style_map_rev))
        elements.append(make_para('待补充', '新正文', style_map_rev))

    return elements

def summarize(desc):
    if not desc:
        return '待补充'
    for s in re.split(r'[。；\n]', desc):
        s = s.strip()
        if len(s) > 10 and '【' not in s:
            return s[:200]
    return desc[:200]

def extract_ui(feat):
    desc = feat['desc']
    if not desc:
        return ['待补充UI图']

    lines = []
    # Parse all 【keyword】 sections
    has_keywords = '【' in desc
    if has_keywords:
        segments = re.split(r'(?=【)', desc)
        for seg in segments:
            seg = seg.strip()
            if not seg:
                continue
            if '】' in seg:
                seg = seg.replace('】', '：', 1)
            lines.append(seg)
    else:
        # Prose description — include as-is
        lines.append(desc)

    # Only add "待补充UI图" if we have no content at all
    if not lines:
        lines.append('待补充UI图')

    # Universal states
    lines.extend([
        '触发条件：进入会话监控页对应区域时自动加载。',
        '默认态：页面初始加载完成后的静态展示状态。',
        'loading态：数据加载过程中展示加载动画或骨架屏。',
        '空态：无数据时展示空状态提示。',
        '异常态：接口失败时展示错误信息并提供重试。',
        'toast提示：操作成功/失败时展示轻提示。',
        '重试机制：接口失败支持手动点击重试按钮。',
        '降级逻辑：接口异常时优先使用缓存数据。',
    ])
    return lines

def extract_calculations(modules, mod_name):
    mod = modules.get(mod_name)
    if not mod:
        return ['不涉及']
    lines = []
    for f in mod['features']:
        desc = f['desc']
        formulas = re.findall(r'[^。；\n]*?=[^。；\n]*?(?:%|×|÷|\d)', desc)
        for fm in formulas:
            fm = fm.strip()
            if len(fm) > 10:
                lines.append(fm)
        mr = f.get('metric_rules', '')
        if mr:
            for l in mr.split('\n'):
                l = l.strip()
                if l and ('=' in l or '▸' in l or '→' in l):
                    lines.append(l)
    return lines if lines else ['详见各功能描述中的指标定义。']

def extract_base_data(modules, mod_name):
    mod = modules.get(mod_name)
    if not mod:
        return ['待补充']
    lines = []
    for f in mod['features']:
        desc = f['desc']
        for kw in ['数据来源', '上下游']:
            m = re.findall(rf'【{kw}】([^【]+)', desc)
            for x in m:
                lines.append(f'{kw}：{x.strip()}')
    return lines if lines else ['待补充']

def extract_biz_rules(modules, mod_name):
    mod = modules.get(mod_name)
    if not mod:
        return ['待补充']
    lines = []
    for f in mod['features']:
        mr = f.get('metric_rules', '')
        if mr:
            for l in mr.split('\n'):
                l = l.strip()
                if l:
                    lines.append(l)
        refresh = re.findall(r'【刷新机制】([^【]+)', f['desc'])
        for r in refresh:
            lines.append(f'刷新机制：{r.strip()}')
    return lines if lines else ['待补充']

# ── Version update ──────────────────────────────────────
def update_version(body):
    for t in body.iter(f'{{{W}}}t'):
        if t.text and 'V1.0' in t.text:
            t.text = t.text.replace('V1.0', 'V1.1')
            print("  Version updated: V1.0 → V1.1")
            return
    print("  Warning: V1.0 not found for version update.")

# ── Feature list table update ───────────────────────────
def update_feature_list_table(body, modules, style_map):
    """Update the 1.2 功能清单 table with new module data."""
    # Find the table after "功能清单" H2 heading (or after the H1 + H2)
    tables = body.findall(f'{{{W}}}tbl')

    # Strategy: find the first table that appears after '功能清单' H1 heading
    # and before the next H1
    feature_list_table = None
    in_feature_list = False

    for child in list(body):
        if child.tag == f'{{{W}}}p':
            style = get_style_name(child, style_map)
            text = get_text(child)
            if style == '新标题1' and '功能清单' in text:
                in_feature_list = True
                continue
            if in_feature_list and style == '新标题1':
                in_feature_list = False
                break
        if in_feature_list and child.tag == f'{{{W}}}tbl':
            feature_list_table = child
            break

    if feature_list_table is None:
        print("  Warning: Could not find 功能清单 table.")
        return

    # Parse existing table structure
    rows = feature_list_table.findall(f'{{{W}}}tr')
    if len(rows) < 2:
        print("  Warning: 功能清单 table has fewer than 2 rows.")
        return

    # Keep header row (first row), remove others
    header_row = rows[0]
    for row in rows[1:]:
        feature_list_table.remove(row)

    # Add new module rows
    seq = 1
    for mod_name, mod in modules.items():
        tr = etree.SubElement(feature_list_table, f'{{{W}}}tr')

        # Determine the number of columns from header
        header_cells = header_row.findall(f'{{{W}}}tc')
        num_cols = len(header_cells)

        # Copy cell properties from header for consistency
        for ci in range(num_cols):
            tc = etree.SubElement(tr, f'{{{W}}}tc')
            tcPr = etree.SubElement(tc, f'{{{W}}}tcPr')

            # Simple properties
            tcW = etree.SubElement(tcPr, f'{{{W}}}tcW')
            tcW.set(f'{{{W}}}w', 'auto')
            tcW.set(f'{{{W}}}type', 'auto')

            # Add paragraph with text
            p = etree.SubElement(tc, f'{{{W}}}p')
            r = etree.SubElement(p, f'{{{W}}}r')
            t = etree.SubElement(r, f'{{{W}}}t')

            if ci == 0:
                t.text = str(seq)
            elif ci == 1:
                t.text = mod_name
            elif ci == 2:
                # Summary of all feature descriptions
                descs = []
                for f in mod['features']:
                    biz = f['biz_desc'] if f['biz_desc'] else summarize(f['desc'])
                    descs.append(biz)
                t.text = '；'.join(descs)
            else:
                t.text = ''

        seq += 1

    print(f"  功能清单: updated with {len(modules)} module(s).")

# ── Main ────────────────────────────────────────────────
def main():
    print("Step 0: Parsing demand table...")
    modules = parse_demand()
    print(f"  Modules: {list(modules.keys())}")
    for mn, m in modules.items():
        for f in m['features']:
            print(f"    - {f['name']}")

    print("\nStep 1: Copying template...")
    out_path = copy_template()
    print(f"  Output: {out_path}")

    print("\nStep 2: Building style map...")
    style_map = build_style_map(out_path)
    # Reverse map for writing
    style_map_rev = {v: k for k, v in style_map.items()}
    print(f"  Mapped {len(style_map)} styles")

    print("\nStep 3: Reading document.xml...")
    import zipfile
    with zipfile.ZipFile(out_path, 'r') as z:
        doc_xml = etree.fromstring(z.read('word/document.xml'))
    body = doc_xml.find(f'{{{W}}}body')
    body_children = list(body)

    # ── Phase: Scan all anchor points ──
    FIXED_TAIL_KW = ['数据/接口', '语音转文字', '非功能性需求', '其他']
    PREFIX_KW = ['功能清单', '角色清单', '业务流程']

    toc_title_idx = None
    toc_begin_para = None
    toc_end_para = None
    toc_style_indices = set()
    dynamic_start_para = None
    dynamic_end_para = None
    toc_insert_ref = None  # Reference element for TOC insertion

    in_toc_field = False

    for i, child in enumerate(body_children):
        if child.tag != f'{{{W}}}p':
            continue

        style = get_style_name(child, style_map)
        text = get_text(child)

        # TOC field detection
        if not in_toc_field:
            fc_begin = child.findall(f'.//{{{W}}}fldChar[@{{{W}}}fldCharType="begin"]')
            if fc_begin:
                instr = child.findall(f'.//{{{W}}}instrText')
                for it in instr:
                    if it.text and 'TOC' in it.text:
                        in_toc_field = True
                        toc_begin_para = child
                        toc_style_indices.add(i)
                        break

        if in_toc_field:
            toc_style_indices.add(i)
            fc_end = child.findall(f'.//{{{W}}}fldChar[@{{{W}}}fldCharType="end"]')
            if fc_end:
                toc_end_para = child
                in_toc_field = False

        # "目录" title
        if ('目录' in text or text == '目') and toc_title_idx is None and toc_begin_para is not None and i < list(body_children).index(toc_begin_para):
            toc_title_idx = i

        # toc style paragraphs (after TOC field ends — Word may spill rendered content)
        if 'toc' in style.lower() and toc_end_para is not None:
            toc_style_indices.add(i)

        # Dynamic zone & TOC insertion
        if style == '新标题1' and text:
            if any(pk in text for pk in PREFIX_KW):
                continue
            if any(ft in text for ft in FIXED_TAIL_KW):
                if dynamic_start_para is not None and dynamic_end_para is None:
                    dynamic_end_para = child
                    print(f"  Dynamic zone end: '{text}'")
            elif dynamic_start_para is None:
                dynamic_start_para = child
                print(f"  Dynamic zone start: '{text}'")

        # TOC insertion point: first 新标题2 = '*需求背景'
        if toc_insert_ref is None and style == '新标题2' and '需求背景' in text:
            toc_insert_ref = child
            print(f"  TOC insert before: '{text[:60]}'")

    # Fallback: TOC insertion before 新标题1='功能清单'
    if toc_insert_ref is None:
        for child in body_children:
            if child.tag == f'{{{W}}}p':
                style = get_style_name(child, style_map)
                text = get_text(child)
                if style == '新标题1' and text == '功能清单':
                    toc_insert_ref = child
                    print(f"  TOC insert (fallback) before: '{text}'")
                    break

    print(f"  TOC elements to delete: {len(toc_style_indices)}")
    print(f"  TOC title idx: {toc_title_idx}")

    # ── Phase: Delete ──
    print("\nStep 4: Deleting old TOC + dynamic zone...")
    to_remove = set()

    # TOC elements
    if toc_title_idx is not None:
        to_remove.add(body_children[toc_title_idx])
    for i in toc_style_indices:
        to_remove.add(body_children[i])

    # Dynamic zone: between dynamic_start and dynamic_end (exclusive of end)
    if dynamic_start_para is not None and dynamic_end_para is not None:
        in_zone = False
        for child in body_children:
            if child is dynamic_start_para:
                in_zone = True
            if child is dynamic_end_para:
                in_zone = False
                break
            if in_zone:
                to_remove.add(child)

    for el in to_remove:
        try:
            body.remove(el)
        except Exception:
            pass
    print(f"  Removed {len(to_remove)} elements.")

    # ── Phase: Generate new content ──
    print("\nStep 5: Generating new chapters...")
    new_elements = generate_feature_sections(modules, style_map_rev)
    print(f"  Generated {len(new_elements)} elements.")

    # Find fixed tail first chapter
    body_children = list(body)
    insert_ref = None
    for child in body_children:
        if child.tag == f'{{{W}}}p':
            style = get_style_name(child, style_map)
            text = get_text(child)
            if style == '新标题1' and any(ft in text for ft in FIXED_TAIL_KW):
                insert_ref = child
                print(f"  Insert before: '{text}'")
                break

    if insert_ref is None:
        print("  ERROR: Cannot find fixed tail insertion point!")
        return

    for elem in new_elements:
        insert_ref.addprevious(elem)
    print("  New chapters inserted.")

    # ── Phase: Insert TOC ──
    print("\nStep 6: Inserting TOC...")
    body_children = list(body)

    # Re-find TOC insertion point
    toc_anchor = None
    for child in body_children:
        if child.tag == f'{{{W}}}p':
            style = get_style_name(child, style_map)
            text = get_text(child)
            if style == '新标题2' and '需求背景' in text:
                toc_anchor = child
                break

    if toc_anchor is None:
        for child in body_children:
            if child.tag == f'{{{W}}}p':
                style = get_style_name(child, style_map)
                text = get_text(child)
                if style == '新标题1' and text == '功能清单':
                    toc_anchor = child
                    break

    if toc_anchor:
        toc_title = make_para('目    录', 'Normal', style_map_rev)
        toc_field = make_toc_field()
        toc_anchor.addprevious(toc_field)
        toc_anchor.addprevious(toc_title)
        print("  TOC inserted.")
    else:
        print("  WARNING: TOC not inserted.")

    # ── Phase: Version ──
    print("\nStep 7: Updating version...")
    update_version(body)

    # ── Phase: Feature list table ──
    print("\nStep 7b: Updating 功能清单 table...")
    update_feature_list_table(body, modules, style_map)

    # ── Phase: Cleanup empty paragraphs ──
    print("\nStep 8: Cleaning empty paragraphs...")
    body_children = list(body)
    consecutive = 0
    empty_remove = []
    for child in body_children:
        if child.tag == f'{{{W}}}p':
            style = get_style_name(child, style_map)
            text = get_text(child)
            if not text and style == '':
                consecutive += 1
                if consecutive > 1:
                    empty_remove.append(child)
            else:
                consecutive = 0

    for el in empty_remove:
        try:
            body.remove(el)
        except Exception:
            pass
    print(f"  Removed {len(empty_remove)} empty paragraphs.")

    # ── Phase: Save ──
    print("\nStep 9: Saving...")
    tmp = out_path + '.tmp'
    with zipfile.ZipFile(out_path, 'r') as zin:
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == 'word/settings.xml':
                    sxml = etree.fromstring(data)
                    if sxml.find(f'{{{W}}}updateFields') is None:
                        uf = etree.SubElement(sxml, f'{{{W}}}updateFields')
                        uf.set(f'{{{W}}}val', 'true')
                        data = etree.tostring(sxml, xml_declaration=True, encoding='UTF-8', standalone=True)
                zout.writestr(item, data)

    with zipfile.ZipFile(tmp, 'r') as zin:
        with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == 'word/document.xml':
                    data = etree.tostring(doc_xml, xml_declaration=True, encoding='UTF-8', standalone=True)
                zout.writestr(item, data)
    os.remove(tmp)

    print(f"\n{'='*60}")
    print("PRD generation complete!")
    print(f"Output: {out_path}")
    print(f"Modules: {len(modules)}")
    for mn, m in modules.items():
        print(f"  {mn}: {len(m['features'])} features")
    print(f"Open in Word: right-click TOC → Update Field to refresh.")
    print(f"{'='*60}")
    return out_path

if __name__ == '__main__':
    main()
