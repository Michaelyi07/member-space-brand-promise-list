#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
docx_precheck.py — 正式中文商务 docx 交付前强制门禁（检查 + 自动手术）

用法:
    python docx_precheck.py <file.docx>            # 检查 + 自动修复 + 复验
    python docx_precheck.py <file.docx> --check    # 只检查不修改（exit 0=干净, 1=有问题, 2=运行错误）

修复项（对应 2026-09-05/06 三次实锤故障）:
  F1 keepNext/keepLines        → 标题前黑方块（Word 显示编辑标记时）
  F2 numPr 潜伏挂载            → 项目符号 □ 方块（WPS/缺字体环境）
  F3 pBdr 段落左边框           → 文字左侧竖线 = AI 味（用户红线）
  F4 中文字体名/微软雅黑       → 正文字体改 SimSun、标题样式改 SimHei（四槽英文）
  F5 media 空但有 drawing      → 图片假嵌入提示（需人工确认）

规则:
  - 修复前自动备份为 <file>.precheck_bak_<时间戳>.docx
  - 修复后 python-docx 开包验证不损坏
  - 四槽字体: w:ascii / w:hAnsi / w:eastAsia / w:cs 全部设英文名
  - 中文字体名（宋体/黑体/微软雅黑等）一律替换为英文 SimSun/SimHei
"""
import sys, os, re, shutil, zipfile, tempfile, datetime

# 允许的正文字体（英文槽名）; 标题样式单独用 HEADING_FONT
BODY_FONT = "SimSun"
HEADING_FONT = "SimHei"
# 需要清掉的中文字体名（含渲染器兼容差的）→ 映射到正文/标题英文名
CN_FONT_NAMES = ["微软雅黑", "Microsoft YaHei", "宋体", "SimSun-ExtB", "黑体", "楷体", "KaiTi", "仿宋", "FangSong"]
HEADING_STYLE_IDS = re.compile(r'w:styleId="(Heading[1-9]|Title|Subtitle|TOCHeading)"')

def load(path):
    z = zipfile.ZipFile(path)
    parts = {n: z.read(n) for n in z.namelist()}
    z.close()
    return parts

def save(parts, path):
    tmp = path + ".tmp_precheck"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)
    shutil.move(tmp, path)

def counts(parts):
    d = parts["word/document.xml"].decode("utf-8", "ignore")
    s = parts.get("word/styles.xml", b"").decode("utf-8", "ignore")
    return {
        "keepNext": d.count("keepNext") + s.count("keepNext"),
        "keepLines": d.count("keepLines") + s.count("keepLines"),
        "numPr_doc": len(re.findall(r"<w:numPr>", d)),
        "numPr_styles": len(re.findall(r"<w:numPr>", s)),
        "pBdr": len(re.findall(r"<w:pBdr>", d)),
        "cn_fonts": sum(d.count(f) + s.count(f) for f in CN_FONT_NAMES),
        "drawing": d.count("<w:drawing"),
        "media": [n for n in parts if n.startswith("word/media/") and parts[n]],
    }

def fix(parts):
    report = []
    d = parts["word/document.xml"].decode("utf-8", "ignore")
    s = parts.get("word/styles.xml", b"").decode("utf-8", "ignore")

    # F1 keepNext/keepLines（document + styles 全删）
    n1 = d.count("<w:keepNext/>") + s.count("<w:keepNext/>") + d.count("<w:keepLines/>") + s.count("<w:keepLines/>")
    if n1:
        d = re.sub(r"<w:keepNext\s*/>", "", d)
        d = re.sub(r"<w:keepLines\s*/>", "", d)
        s = re.sub(r"<w:keepNext\s*/>", "", s)
        s = re.sub(r"<w:keepLines\s*/>", "", s)
        report.append(f"F1 删除 keepNext/keepLines 标记 {n1} 处")

    # F2 numPr 潜伏挂载（styles.xml 里的自动编号定义整块删除; document.xml 不动——如正文真有编号应转文本标记）
    n2 = len(re.findall(r"<w:numPr>.*?</w:numPr>", s))
    if n2:
        s = re.sub(r"<w:numPr>.*?</w:numPr>", "", s, flags=re.S)
        report.append(f"F2 清除 styles.xml 潜伏 numPr {n2} 处")

    # F3 pBdr 段落左边框（文字左侧竖线 = AI 味红线）
    n3 = len(re.findall(r"<w:pBdr>.*?</w:pBdr>", d))
    if n3:
        d = re.sub(r"<w:pBdr>.*?</w:pBdr>", "", d, flags=re.S)
        report.append(f"F3 删除段落左边框 pBdr {n3} 处")

    # F4 字体: 中文字体名/微软雅黑 → 四槽英文
    def swap_fonts(x, is_style):
        total = 0
        for f in CN_FONT_NAMES:
            for slot in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
                pat = f'{slot}="{f}"'
                if pat in x:
                    total += x.count(pat)
                    x = x.replace(pat, f'{slot}="{BODY_FONT}"')
        # 主题字体引用（Heading 样式常见 majorEastAsia 等）→ 黑体
        for slot in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            for theme in ("majorHAnsi", "majorEastAsia", "majorBidi", "minorHAnsi", "minorEastAsia", "minorBidi"):
                pat = f'{slot}="{theme}"'
                if pat in x:
                    total += x.count(pat)
                    x = x.replace(pat, f'{slot.replace("Theme","")}="{HEADING_FONT if is_style else BODY_FONT}"')
        return x, total

    d, n_doc = swap_fonts(d, is_style=False)
    s, n_sty = swap_fonts(s, is_style=True)
    # Heading 样式内的 SimSun → SimHei（标题用黑体）
    def heading_font(m):
        body = m.group(0)
        return body.replace(f'w:ascii="{BODY_FONT}"', f'w:ascii="{HEADING_FONT}"') \
                   .replace(f'w:eastAsia="{BODY_FONT}"', f'w:eastAsia="{HEADING_FONT}"') \
                   .replace(f'w:hAnsi="{BODY_FONT}"', f'w:hAnsi="{HEADING_FONT}"') \
                   .replace(f'w:cs="{BODY_FONT}"', f'w:cs="{HEADING_FONT}"')
    s = re.sub(r'<w:style w:type="[^"]*" w:styleId="(?:Heading[1-9]|Title)".*?</w:style>', heading_font, s, flags=re.S)
    if n_doc + n_sty:
        report.append(f"F4 字体替换: 正文 {n_doc} 处→{BODY_FONT}, 样式 {n_sty} 处→{BODY_FONT}/{HEADING_FONT}")

    parts["word/document.xml"] = d.encode("utf-8")
    if "word/styles.xml" in parts or s:
        parts["word/styles.xml"] = s.encode("utf-8")
    return parts, report

def openable(path):
    """python-docx 开包验证"""
    try:
        from docx import Document
        Document(path)
        return True
    except Exception as e:
        print(f"  [!] 开包异常: {e}")
        return False

def main():
    if len(sys.argv) < 2:
        print(__doc__); sys.exit(2)
    path = os.path.abspath(sys.argv[1])
    check_only = "--check" in sys.argv
    if not os.path.exists(path):
        print(f"文件不存在: {path}"); sys.exit(2)

    parts = load(path)
    c = counts(parts)
    problems = (c["keepNext"] or c["keepLines"] or c["numPr_styles"]
                or c["pBdr"] or c["cn_fonts"]
                or (c["drawing"] and not c["media"]))
    print("=== 交付前检查 ===")
    for k, v in c.items():
        print(f"  {k}: {v}")
    if check_only:
        sys.exit(0 if not problems else 1)
    if not problems:
        print("全部干净，无需修复。")
        sys.exit(0)

    # 备份
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    bak = f"{path}.precheck_bak_{ts}.docx"
    shutil.copy2(path, bak)
    print(f"已备份: {bak}")

    parts, report = fix(parts)
    save(parts, path)

    # 复验
    parts2 = load(path)
    c2 = counts(parts2)
    print("=== 修复动作 ===")
    for r in report: print(f"  {r}")
    print("=== 修复后复验 ===")
    for k, v in c2.items(): print(f"  {k}: {v}")
    if not openable(path):
        print("[!] 修复后文档损坏，回滚备份")
        shutil.copy2(bak, path); sys.exit(2)
    bad = (c2["keepNext"] or c2["keepLines"] or c2["numPr_styles"] or c2["pBdr"] or c2["cn_fonts"])
    print("结果:", "仍有残留，需人工处理" if bad else "全部清零，可交付（记得另行走目检+禁用词扫描）")
    sys.exit(1 if bad else 0)

if __name__ == "__main__":
    main()
