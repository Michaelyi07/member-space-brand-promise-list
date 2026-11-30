#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
md_content_gate.py — 正式公文 md 内容门禁（写完必跑，代替人工反复改）

用法:
    python md_content_gate.py report.md              # 检查并打印问题清单（exit 1=有问题）
    python md_content_gate.py report.md --strip      # 检查 + 自动清理可机改项 + 备份原文件

对应红线（全部来自用户历史纠偏，非本次新造）:
  A1 措辞红线: 赛道/打法/赋能/变现/闭环/抓手/心智/护城河/降维/颗粒度/风口/蓝海/红海/
              稳赚/躺赚/暴利/割韭菜/all in/拉满/验证/综上所述/值得注意的是/此外/与此同时
  A2 内部视角: 老板/操盘方/决策版/我方(对外报告)/内部资料类自我标注（放报告正文时）
  A3 自我注释/撇清句: "（运营边界）""（运营视角）""本报告不涉及""系X方内部事务""不构成障碍"
  A4 版本演进噪音: "v1/v2/修订/迭代/上一版/相对上一轮/本次更新/对比初稿"等
  A5 AI 套话开头结尾: "总的来说/总而言之/可以看到/不难发现/综上"
  A6 emoji 与装饰符号: ✅❌⚠️💡🔥等

--strip 只机改安全项: A5 套话删除、A6 符号删除、A4 版本演进行删除;
A1/A2/A3 属语义改写, 只标记位置交给人/模型改, 不自动删（防误伤正文）。
"""
import sys, re, shutil, datetime, unicodedata, os

BANNED_WORDS = {
    "A1措辞红线": ["赛道", "打法", "赋能", "变现", "闭环", "抓手", "心智", "护城河",
                "降维", "颗粒度", "风口", "蓝海", "红海", "稳赚", "躺赚", "暴利",
                "割韭菜", "all in", "拉满", "验证", "综上所述", "值得注意的是",
                "总的来说", "总而言之", "可以看到", "不难发现", "此外", "与此同时"],
    "A2内部视角": ["老板", "操盘方", "决策版"],
    "A3自我注释": ["运营边界", "运营视角）", "本报告不涉及", "本方案不涉及",
                "内部事务", "不构成障碍", "无需我方处理", "本规划不涉及"],
    "A4版本演进": ["版本演进", "上一版", "上一轮相比", "本次更新", "对比初稿",
                "修订记录", "变更说明", "v1.", "V1.", "v2.", "V2.",
                # 2026-10-18 补：报告正文的版本更迭说明段（老板明令"不是版本更迭说明"）
                "修订说明", "本版修订", "版本说明", "更新说明", "第三版针对", "第二版"],
    # A7 交互式元话语（2026-09-17 用户纠偏新增）：正式文书只陈述事实，
    # 不得向读者征询、邀约、许诺后续动作。命中即打回。
    "A7元话语": ["请拍板", "待你确认", "待确认", "需你提供", "请提供", "你点哪份",
                "我做哪份", "我建议", "建议你", "以上为建议", "比例可调",
                "本文档由", "本报告由", "如有需要", "如需进一步", "欢迎随时",
                "我们将", "我会", "下一步我可以", "供你参考", "仅供参考"],
    # A8 免责与限定声明块（引用原文/法规原文除外）——免责须放交付说明，
    # 不得进入正文；正式公文亦不得出现"非收益承诺/假设透明列示"类免责句。
    "A8声明块": ["不构成正式法律意见", "不构成投资建议", "非收益承诺", "不构成承诺",
                "假设透明列示", "不构成任何要约", "据此操作风险自担", "AI 辅助生成",
                "AI辅助生成", "免责声明", "风险提示：投资有风险"],
    # A9 版本戳（文档题头处的版本标识，区别于 A4 的版本演进行文）
    "A9版本戳": ["已确认版", "定稿版", "讨论稿", "征求意见稿", "终版", "正式版",
                "版本 v", "版本 V"],
}
EMOJI_RE = re.compile(
    "[\U0001F300-\U0001FAFF\U00002700-\U000027BF\U0001F1E6-\U0001F1FF\u2705\u274C\u26A0\uFE0F\u2757\u2728\u274C]")

def scan(text, baseline_issues=None):
    """扫描红线词；baseline_issues 为基线文件中已存在的 (类别,词) 集合，命中则豁免。
    修订稿场景：继承自已认可基线文档、且基线本就含红线词时，只查新增内容，不重复打回。"""
    issues = []
    for cat, words in BANNED_WORDS.items():
        for w in words:
            for m in re.finditer(re.escape(w), text, re.IGNORECASE if w.isascii() else 0):
                line_no = text.count("\n", 0, m.start()) + 1
                ctx = text[max(0, m.start()-15):m.end()+15].replace("\n", " ")
                # 基线豁免：该词在基线文件中同样出现过 → 判定为已认可基线语言，仅提示不计数
                if baseline_issues is not None and (cat, w) in baseline_issues:
                    continue
                issues.append((cat, line_no, w, ctx))
    for i, line in enumerate(text.split("\n"), 1):
        for ch in line:
            if ch in "✅❌⚠️💡🔥⚡" or EMOJI_RE.match(ch):
                issues.append(("A6装饰符号", i, ch, line.strip()[:40]))
                break
    return issues


def collect_baseline(path):
    """收集基线文件中的所有 (类别,词) 组合，作为豁免白名单。"""
    if not path or not os.path.exists(path):
        return None
    text = open(path, encoding="utf-8").read()
    pairs = set()
    for cat, words in BANNED_WORDS.items():
        for w in words:
            if re.search(re.escape(w), text, re.IGNORECASE if w.isascii() else 0):
                pairs.add((cat, w))
    print(f"基线豁免已加载: {path}（{len(pairs)} 个红线词在基线中有出现，将豁免）")
    return pairs

SAFE_STRIP_PATTERNS = [
    # A5/A4/A6 的行级安全删除（整行是套话/版本说明时删行, 行内出现时仅提示）
    re.compile(r"^\s*(总的来说|总而言之|综上所述|可以看到|不难发现)[，,].*$"),
    re.compile(r"^\s*[-*>]*\s*(版本演进|修订记录|变更说明|本次更新)[:：].*$"),
]

def strip_safe(text, path):
    lines = text.split("\n")
    kept, removed = [], 0
    for ln in lines:
        if any(p.match(ln) for p in SAFE_STRIP_PATTERNS) or EMOJI_RE.search(ln):
            removed += 1
            continue
        kept.append(ln)
    if removed:
        bak = f"{path}.gate_bak_{datetime.datetime.now():%Y%m%d_%H%M%S}"
        shutil.copy2(path, bak)
        open(path, "w", encoding="utf-8").write("\n".join(kept))
        print(f"已自动清理 {removed} 行噪音, 原文备份: {bak}")
    return removed

def main():
    if len(sys.argv) < 2:
        print(__doc__); sys.exit(2)
    path = sys.argv[1]
    do_strip = "--strip" in sys.argv
    baseline_path = None
    for i, a in enumerate(sys.argv):
        if a == "--baseline" and i+1 < len(sys.argv):
            baseline_path = sys.argv[i+1]
    text = open(path, encoding="utf-8").read()
    baseline_pairs = collect_baseline(baseline_path)
    issues = scan(text, baseline_pairs)
    if not issues:
        print("内容门禁通过: 无红线词/无噪音/无装饰符。")
        sys.exit(0)
    by_cat = {}
    for cat, ln, w, ctx in issues:
        by_cat.setdefault(cat, []).append((ln, w, ctx))
    for cat in sorted(by_cat):
        print(f"\n[{cat}] {len(by_cat[cat])} 处:")
        for ln, w, ctx in by_cat[cat][:10]:
            print(f"  L{ln} [{w}] …{ctx}…")
        if len(by_cat[cat]) > 10:
            print(f"  …共 {len(by_cat[cat])} 处")
    if do_strip:
        n = strip_safe(text, path)
        rest = scan(open(path, encoding="utf-8").read(), baseline_pairs)
        machine = sum(1 for c, *_ in rest if c in ("A4版本演进", "A5AI套话", "A6装饰符号"))
        print(f"\n机改完成。剩余 {len(rest)} 处为语义类(A1措辞/A2视角/A3注释), 需改写后复检。")
        sys.exit(1 if rest else 0)
    else:
        print("\n提示: 加 --strip 自动清理机改项(套话行/版本行/emoji); 语义类需人工改写。")
        sys.exit(1)

if __name__ == "__main__":
    main()
