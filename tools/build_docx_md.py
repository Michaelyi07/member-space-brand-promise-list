#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_docx_md.py — Markdown 一键转正式中文商务 docx（零 LLM 往返）

用途: 替代"读 md → 我写 HTML → 跑转换管线 → XML 手术"的多轮 token 消耗链路。
      一个脚本从 md 直达合规 docx，LLM 只需要起一个 Bash 调用。

排版规范（= docx-formal-report SKILL 铁律二 人类商务风）:
  - 正文 SimSun 11pt，行距 1.5，首行缩进 2 字符
  - 标题 SimHei 加粗: H1 15pt / H2 13pt / H3 12pt（四槽英文）
  - 表头 #F2F2F2 中性灰底、细边框；表内 10pt
  - 页边距 2.5cm / A4；页脚居中页码（PAGE 域，有 H1 时 titlePg 首页无码）
  - 不用自动编号/项目符号（numPr=0）；无彩色装饰、无边框竖线（pBdr=0）
  - 粗体 **x** 与表格 | | 支持；"---" 分隔线忽略；> 引用转普通段落

产出即通过 docx_precheck.py 门禁（keepNext/numPr/pBdr/中文字体 全部为零）。
交付前仍需: Word COM 渲 PDF 逐页目检 + 禁用词扫描。

用法:
    python build_docx_md.py input.md -o output.docx
    python build_docx_md.py input.md -o output.docx --title "报告标题" --date "2026年9月6日" --meta "保密级别：内部资料"
"""
import sys, re, os, argparse

def set_font(run, name, size, bold=False, color=None):
    from docx.shared import Pt, RGBColor
    from docx.oxml.ns import qn
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    r = run._element.get_or_add_rPr().get_or_add_rFonts()
    for k in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        r.set(qn(k), name)
    if color:
        run.font.color.rgb = RGBColor(*color)

INLINE = re.compile(r'(\*\*.+?\*\*)')

def add_runs(p, text, font, size, bold=False, color=None):
    """处理 **粗体** 行内标记"""
    for seg in INLINE.split(text):
        if not seg:
            continue
        if seg.startswith('**') and seg.endswith('**'):
            set_font(p.add_run(seg[2:-2]), font, size, bold=True, color=color)
        else:
            set_font(p.add_run(seg), font, size, bold=bold, color=color)

def parse_md(md):
    """极简 md 解析: 标题/表格/段落/列表行（含块间隔标记 gap）"""
    lines = md.split('\n')
    blocks, i = [], 0
    prev_blank = True
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == '---':
            prev_blank = True
            i += 1; continue
        gap = prev_blank
        prev_blank = False
        m = re.match(r'^(#{1,4})\s+(.*)', line)
        if m:
            blocks.append(('h%d' % len(m.group(1)), gap, m.group(2).strip()))
            i += 1; continue
        # 插图: ![图注](相对路径.png) —— 路径按 md 文件所在目录解析
        m = re.match(r'^!\[([^\]]*)\]\(([^)]+)\)\s*$', line)
        if m:
            blocks.append(('img', gap, (m.group(1).strip(), m.group(2).strip())))
            i += 1; continue
        # 表格: 当前行含 | 且下一行是分隔行
        if '|' in line and i + 1 < len(lines) and re.match(r'^\s*\|[\s:\-|]+\|\s*$', lines[i+1]):
            rows = []
            while i < len(lines) and '|' in lines[i]:
                cells = [c.strip() for c in lines[i].strip().strip('|').split('|')]
                if not re.match(r'^[\s:\-]+$', ''.join(cells)):
                    rows.append(cells)
                i += 1
            blocks.append(('table', gap, rows)); continue
        # 列表行 → 转普通段落带文本标记（防 numPr）
        m = re.match(r'^\s*[-*]\s+(.*)', line)
        if m:
            blocks.append(('p', gap, '· ' + m.group(1).strip()))
            i += 1; continue
        m = re.match(r'^\s*(\d+)\.\s+(.*)', line)
        if m:
            blocks.append(('p', gap, f"{m.group(1)}. {m.group(2).strip()}"))
            i += 1; continue
        blocks.append(('p', gap, line.strip()))
        i += 1
    return blocks

def build(md_path, out_path, title=None, date=None, meta_lines=None):
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    md = open(md_path, encoding='utf-8').read()
    blocks = parse_md(md)
    base_dir = os.path.dirname(os.path.abspath(md_path))

    doc = Document()
    # 页面: A4 + 2.5cm 边距
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    for a in ('top_margin', 'bottom_margin', 'left_margin', 'right_margin'):
        setattr(sec, a, Cm(2.5))

    # Normal 样式: 宋体 11pt 1.5倍行距
    st = doc.styles['Normal']
    st.font.name = 'SimSun'; st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')
    st.paragraph_format.line_spacing = 1.5

    def shade_cell(cell, hexcolor):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear'); shd.set(qn('w:fill'), hexcolor)
        tcPr.append(shd)

    first_h1 = title  # 用户显式传了标题则用它, 否则用第一个 H1
    h1_count = 0
    h1_title_text = None
    prev_table = False  # 上一块是否为表格（决定表格后是否空行）
    for kind, gap, payload in blocks:
        if kind == 'h1':
            if prev_table and gap:
                doc.add_paragraph()
            prev_table = False
            h1_count += 1
            if h1_count == 1:
                if title:
                    first_h1 = title
                    continue  # 用户传了 --title: 跳过 md 里的第一个 H1, 避免与封面标题重复
                first_h1 = payload
                h1_title_text = payload
            # H1 = 文档主标题/一级章节: 黑体15pt居中(第一个) / 左对齐(后续)
            if h1_count == 1:
                # 主标题: 黑体22pt深蓝居中(商务封面风)
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_after = Pt(10)
                run = p.add_run(payload if not title else title)
                run.font.name = 'SimHei'; run.font.size = Pt(22); run.font.bold = True
                run.font.color.rgb = RGBColor(0x1A, 0x23, 0x7E)
                r = run._element.get_or_add_rPr().get_or_add_rFonts()
                for k in ('w:ascii','w:hAnsi','w:eastAsia','w:cs'): r.set(qn(k), 'SimHei')
                continue
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(8)
            add_runs(p, payload, 'SimHei', 15, bold=True)
        elif kind == 'h2':
            if prev_table and gap:
                doc.add_paragraph()
            prev_table = False
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(10); p.paragraph_format.space_after = Pt(6)
            add_runs(p, payload, 'SimHei', 13, bold=True)
        elif kind == 'h3':
            if prev_table and gap:
                doc.add_paragraph()
            prev_table = False
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8); p.paragraph_format.space_after = Pt(4)
            add_runs(p, payload, 'SimHei', 12, bold=True)
        elif kind == 'h4':
            if prev_table and gap:
                doc.add_paragraph()
            prev_table = False
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(4)
            add_runs(p, payload, 'SimHei', 11, bold=True)
        elif kind == 'table':
            rows = payload
            if not rows: continue
            ncol = max(len(r) for r in rows)
            t = doc.add_table(rows=len(rows), cols=ncol)
            t.style = 'Table Grid'
            # 固定等分列宽（总宽=页面可用宽16cm），禁用 Word 自动布局，防短表头被压缩截断
            t.autofit = False
            from docx.enum.table import WD_TABLE_ALIGNMENT
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            available = Cm(16.0)
            col_w = available / ncol
            for ci in range(ncol):
                for ri_cell in t.columns[ci].cells:
                    ri_cell.width = col_w
            for ri, row in enumerate(rows):
                for ci in range(ncol):
                    cell = t.cell(ri, ci)
                    txt = row[ci] if ci < len(row) else ''
                    cp = cell.paragraphs[0]
                    cp.paragraph_format.line_spacing = 1.2
                    cp.paragraph_format.first_line_indent = Pt(0)
                    if ri == 0:
                        shade_cell(cell, 'F2F2F2')
                        add_runs(cp, txt, 'SimHei', 10, bold=True)
                    else:
                        add_runs(cp, txt, 'SimSun', 10)
            # 跨页表格规范：表头行重复(tblHeader) + 所有行禁止行内分裂(cantSplit),
            # 防止 Word 跨页时续表左侧列渲染丢失/表头不重复
            from docx.oxml.ns import qn as _qn2
            from docx.oxml import OxmlElement as _OE
            for _ri, _tr in enumerate(t.rows):
                _trPr = _tr._tr.get_or_add_trPr()
                _cs = _OE('w:cantSplit')
                _trPr.append(_cs)
                if _ri == 0:
                    _th = _OE('w:tblHeader'); _th.set(_qn2('w:val'), 'true')
                    _trPr.append(_th)
            # 表后不加空行；若表格后确实有"与表格无关"的块，由 gap 标记驱动自然产生
            prev_table = True
        elif kind == 'img':
            caption, rel = payload
            img_path = rel if os.path.isabs(rel) else os.path.join(base_dir, rel)
            if not os.path.exists(img_path):
                raise FileNotFoundError('插图不存在: %s (md 目录=%s)' % (img_path, base_dir))
            if prev_table and gap:
                doc.add_paragraph()
            prev_table = False
            pic_p = doc.add_paragraph()
            pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pic_p.paragraph_format.space_before = Pt(6)
            pic_p.paragraph_format.space_after = Pt(3)
            pic_p.paragraph_format.first_line_indent = Pt(0)
            pic_p.add_run().add_picture(img_path, width=Cm(14.4))
            if caption:
                cap = doc.add_paragraph()
                cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cap.paragraph_format.first_line_indent = Pt(0)
                cap.paragraph_format.space_after = Pt(8)
                cap.paragraph_format.line_spacing = 1.2
                add_runs(cap, caption, 'SimSun', 10.5, color=(0x59, 0x59, 0x59))
        else:
            # 表格→非表格转换：与表格有关（紧邻、gap=False）的段不空行；无关段（空行分隔）才空行
            if prev_table and gap:
                doc.add_paragraph()
            prev_table = False
            # 注释段（"注："开头）顶格不缩进；其余首行缩进2字符
            is_note = payload.startswith('注：') or payload.startswith('注:')
            p = doc.add_paragraph()
            if not is_note:
                p.paragraph_format.first_line_indent = Pt(22)  # 首行缩进2字符
            p.paragraph_format.space_after = Pt(6)
            add_runs(p, payload, 'SimSun', 11)

    # 封面元信息（可选: 标题下方日期/密级行——在标题后插入, 不插到文档最前）
    if date or meta_lines:
        meta_p = doc.add_paragraph()
        meta_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        parts = ([date] if date else []) + (meta_lines or [])
        set_font(meta_p.add_run('  |  '.join(parts)), 'SimSun', 9)
        meta_p.paragraph_format.space_after = Pt(6)
        # 移到标题之后（第一个段落是主标题, index 1 = 标题后; 无标题时 index 0）
        doc.element.body.remove(meta_p._p)
        insert_idx = 1 if h1_count >= 1 else 0
        doc.element.body.insert(insert_idx, meta_p._p)

    # 页脚居中页码 PAGE 域; 有标题时 titlePg 首页无页码
    footer = sec.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = fp.add_run()
    el = OxmlElement('w:fldChar'); el.set(qn('w:fldCharType'), 'begin'); run._r.append(el)
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = ' PAGE '
    run._r.append(it)
    el = OxmlElement('w:fldChar'); el.set(qn('w:fldCharType'), 'end'); run._r.append(el)
    set_font(run, 'SimSun', 9)
    if first_h1:
        # 首页(标题页)不显示页码
        sec.different_first_page_header_footer = True

    # 清理样式表: 删掉 Word 默认模板里潜伏的 numPr（List Bullet 等）
    from docx.oxml.ns import qn as _qn
    styles_el = doc.styles.element
    for numPr in styles_el.findall('.//' + _qn('w:numPr')):
        numPr.getparent().remove(numPr)

    doc.save(out_path)
    print(f"OK -> {out_path}")

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('md')
    ap.add_argument('-o', '--out', required=True)
    ap.add_argument('--title', default=None)
    ap.add_argument('--date', default=None)
    ap.add_argument('--meta', action='append', default=None, help='封面元信息行, 可多次')
    a = ap.parse_args()
    build(a.md, a.out, a.title, a.date, a.meta)

if __name__ == '__main__':
    main()
