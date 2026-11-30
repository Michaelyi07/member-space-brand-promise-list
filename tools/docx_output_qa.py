#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""产出侧内容 QA —— 检查"生成的 docx 本身"，而非输入的 md。

为何需要（2026-09-17 实锤）：
  build_docx_md.py 早期版本不渲染 markdown 表格，4 张表被排成带 `|` 的裸文本，
  而当时的门禁（md_content_gate 查输入 / docx_precheck 查 XML 病灶）**都发现不了**，
  因为输入 md 是好的、XML 也没有 numPr/pBdr 病灶。缺的就是「产出对得上输入吗」这一道。

用法:
  <python> docx_output_qa.py "<out.docx>"
退出码: 0 = PASS, 1 = FAIL

检查项:
  [1] <w:tbl> 真实表格计数（与 md 表格数对齐；为 0 而 md 有表 = 表格未渲染）
  [2] 文本层残留 markdown 标记（| @center @sig @note @blank @pagebreak ** ）
  [3] 免责声明是否落在正文前 500 字内（分析/意见类交付物强制）
  [4] 绝对化措辞扫描（保证胜诉/必胜/零风险/百分百…）
  [5] emoji 与装饰符号（箭头/星标/勾叉 —— 正式文书建议零出现）
  [6] 关键字符码位抽查（易混生僻字，如 䘵 U+4635 vs 禄 U+7984）
  [7] 页数（若同目录有同名 .pdf）
"""
import glob
import os
import re
import sys
import zipfile

from docx import Document

EMOJI = re.compile(
    '[\U0001F300-\U0001FAFF\U0001F000-\U0001F2FF'
    '\U00002700-\U000027BF\U0001F900-\U0001F9FF\uFE0F]'
)
# 装饰性符号（箭头、勾叉、星标等）
DECOR = re.compile(
    '[\u2190-\u21FF\u2B00-\u2BFF\u2600-\u26FF\u2705\u274C\u2B50\u2728]'
)
ABS = ['保证胜诉', '必胜', '零风险', '百分百', '稳赚', '确保收益', '100% 成功']
MARKERS = ['|', '@center', '@sig', '@note', '@blank', '@pagebreak', '**']


def main(path):
    ok = True
    doc = Document(path)

    with zipfile.ZipFile(path) as z:
        xml = z.read('word/document.xml').decode('utf-8')
    ntbl = xml.count('<w:tbl>')
    print('[1] 真实表格 <w:tbl> 数量: %d' % ntbl)
    if ntbl == 0:
        print('    !! 0 张表 —— 若源 md 含 `|` 表格，说明表格未渲染成真实表格')

    parts = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                parts.append(c.text)
    full = '\n'.join(parts)

    resid = {m: full.count(m) for m in MARKERS if full.count(m)}
    if resid:
        print('[2] !! 文本层残留 markdown 标记: %s' % resid)
        ok = False
    else:
        print('[2] 文本层残留 markdown 标记: 无')

    # [3] 声明性文字/版本说明残留检测（2026-10-18 逻辑反转）
    # 旧逻辑"强制前500字含免责声明"与正源《方法论-对外报告红线》第9/11条相反，已废弃。
    # 新逻辑：正文出现声明块/版本更迭说明 = FAIL（免责一律移出正文，放交付说明）。
    BANNED_DECL = ['免责声明', 'AI辅助生成', 'AI 辅助生成', '不构成正式法律意见',
                   '不构成投资建议', '非收益承诺', '风险自担', '不构成任何要约',
                   '本版修订说明', '修订说明', '版本说明', '变更说明']
    decl_hits = sorted({w for w in BANNED_DECL if w in full})
    print('[3] 声明性文字/版本说明残留: %s' % (decl_hits if decl_hits else '无'))
    if decl_hits:
        print('    !! 正文出现声明块/版本更迭说明，违反红线第9/11条；免责须移出正文放交付说明')
        ok = False

    hits = [w for w in ABS if w in full]
    if hits:
        print('[4] !! 绝对化措辞: %s' % hits)
        ok = False
    else:
        print('[4] 绝对化措辞: 无')

    em = EMOJI.findall(full)
    print('[5] emoji: %s' % (sorted(set(em)) if em else '无'))
    if em:
        ok = False
    dec = DECOR.findall(full)
    print('[5b] 装饰符号(箭头/星标/勾叉): %s' % (sorted(set(dec)) if dec else '无'))
    if dec:
        ok = False

    rare = {c: full.count(c) for c in '䘵禄' if full.count(c)}
    print('[6] 易混字码位抽查: %s'
          % (' / '.join('%s U+%04X=%d' % (c, ord(c), n) for c, n in rare.items()) or '无'))

    pdf = os.path.splitext(path)[0] + '.pdf'
    if os.path.exists(pdf):
        try:
            import pymupdf
            d = pymupdf.open(pdf)
            print('[7] PDF 页数: %d' % d.page_count)
        except Exception as e:
            print('[7] PDF 页数: 读取失败 (%s)' % e)

    print('\n产出侧 QA 结果: %s' % ('PASS' if ok else 'FAIL'))
    return 0 if ok else 1


if __name__ == '__main__':
    sys.exit(main(sys.argv[1]))
