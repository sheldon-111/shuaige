# -*- coding: utf-8 -*-
"""
detect_gongwen_ai.py — 政务公文 AI 味 / 瑕疵检测（只报不改）
zhengwu-gongwen v1.2.0 新增模块。

用法:
  python detect_gongwen_ai.py --file 稿件.txt [--revised 改后.txt] [--detail]
  python detect_gongwen_ai.py --text "待检文字……"

输出七项:
  ① 套路词密度主指标（命中数/千字，分级判档）
  ② 高危/低危词命中清单（--detail 显示原文与位置）
  ③ 段尾升华句检测（效果自夸收束，按可核查性原则必删）
  ④ 硬声明扫描（突破/登顶/率先…须有数据支撑或加限定）
  ⑤ P0 政治合规扫描（优先招录/无偿…必改项）
  ⑥ 白名单保护（固定政治提法范围内的命中自动抑制并计数）
  ⑦ 数字保真校验（--revised 时对比改前改后数字集合）
  ⑧ 冲突扫描（同数据出现>=2次提示核对口径）

口径：评分是写作参考值，不承诺通过任何 AI 检测系统；检出的 P0 项必须人工确认后修改。
词库在同级目录 deai_lexicon.json，可按单位口径自行增删。
"""
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
LEXICON_PATH = os.path.join(HERE, "deai_lexicon.json")


def load_lexicon():
    with open(LEXICON_PATH, encoding="utf-8") as f:
        return json.load(f)


def read_text(args):
    if "--file" in args:
        path = args[args.index("--file") + 1]
        with open(path, encoding="utf-8") as f:
            return f.read()
    if "--text" in args:
        return args[args.index("--text") + 1]
    return sys.stdin.read()


def whitelist_spans(text, lex):
    spans = []
    for w in lex["whitelist"]:
        start = 0
        while True:
            i = text.find(w, start)
            if i < 0:
                break
            spans.append((i, i + len(w)))
            start = i + len(w)
    return spans


def in_whitelist(pos, length, spans):
    for a, b in spans:
        if pos >= a - 2 and pos + length <= b + 2:  # 允许2字符容差
            return True
    return False


def find_all(text, word):
    out = []
    start = 0
    while True:
        i = text.find(word, start)
        if i < 0:
            break
        out.append(i)
        start = i + len(word)
    return out


def detect(text, lex):
    spans = whitelist_spans(text, lex)
    suppressed = 0
    high_hits, med_hits = [], []
    for w in lex["high_risk"]:
        for i in find_all(text, w):
            if in_whitelist(i, len(w), spans):
                suppressed += 1
                continue
            high_hits.append((w, i))
    for w in lex["medium_risk"]:
        for i in find_all(text, w):
            if in_whitelist(i, len(w), spans):
                suppressed += 1
                continue
            med_hits.append((w, i))

    # 段尾升华句：取每段末尾30字判断
    paras = [p.strip() for p in re.split(r"[\n。]", text) if p.strip()]
    uplift_hits = []
    for p in paras:
        tail = p[-30:]
        for kw in lex["uplift_endings"]:
            if kw in tail:
                uplift_hits.append(p[-40:])
                break
        else:
            for kw in lex["uplift_tail"]:
                if tail.endswith(kw) or (kw in tail and tail.find(kw) > len(tail) - 16):
                    uplift_hits.append(p[-40:])
                    break

    # 硬声明（含白名单容差：'全国第一'等若在固定提法内不计）
    hard_hits = []
    for w in lex["hard_claims"]:
        for i in find_all(text, w):
            if in_whitelist(i, len(w), spans):
                suppressed += 1
                continue
            hard_hits.append((w, text[max(0, i - 10):i + len(w) + 10]))

    # P0 政治合规
    p0_hits = []
    for rule in lex["p0"]:
        for i in find_all(text, rule["pattern"]):
            p0_hits.append((rule["pattern"], i, rule["why"], rule["fix"]))

    # 语病规则
    grammar_hits = []
    for rule in lex["grammar_rules"]:
        for m in re.finditer(rule["pattern"], text):
            grammar_hits.append((m.group(0), rule["why"], rule["fix"]))

    # 冲突扫描：同一"数字+单位"出现>=2次
    dup_hits = []
    for m in re.finditer(r"\d+(?:\.\d+)?(?:余)?(?:万)?(?:次|场|处|户|名|期|个|款|亿|人次|亿元)", text):
        token = m.group(0)
        if text.count(token) >= 2 and token not in [d[0] for d in dup_hits]:
            dup_hits.append((token, text.count(token)))

    n_chars = max(len(text), 1)
    density = (len(high_hits) * 2 + len(med_hits) + len(uplift_hits) + len(hard_hits)) * 1000.0 / n_chars
    return {
        "n_chars": n_chars,
        "high_hits": high_hits,
        "med_hits": med_hits,
        "uplift_hits": uplift_hits,
        "hard_hits": hard_hits,
        "p0_hits": p0_hits,
        "grammar_hits": grammar_hits,
        "dup_hits": dup_hits,
        "suppressed": suppressed,
        "density": density,
        "spans": spans,
    }


def numbers_of(text):
    return sorted(set(re.findall(r"\d+(?:\.\d+)?(?:万|亿|％|%)?", text)))


def main():
    args = sys.argv[1:]
    lex = load_lexicon()
    text = read_text(args)
    detail = "--detail" in args
    r = detect(text, lex)

    if r["density"] <= 2:
        grade = "干净（≤2/千字）——可直接上报"
    elif r["density"] <= 5:
        grade = "需修剪（2-5/千字）——按六刀删换"
    else:
        grade = "重度（>5/千字）——须整体去AI味"

    print("【政务公文 AI 味 / 瑕疵检测报告】（只报不改）")
    print(f"字数 {r['n_chars']} ｜ 套路词密度 {r['density']:.1f}/千字 ｜ 判档：{grade}")
    print("─" * 46)
    if r["p0_hits"]:
        # 展示去重：短pattern若已被更长的pattern覆盖则不再单列
        all_pats = set(p for p, _, _, _ in r["p0_hits"])
        shown = set()
        print(f"[P0 必改] 政治合规 ×{len(set(w for w, _, _, _ in r['p0_hits']))}")
        for w, i, why, fix in r["p0_hits"]:
            if w in shown or any(w != q and w in q and q in all_pats for q in all_pats):
                continue
            shown.add(w)
            print(f"  「{w}」：{why}")
            print(f"    建议改法：{fix}")
    else:
        print("[P0 必改] 政治合规：未检出（不保证无，请人工复核招聘/帮扶相关表述）")
    if r["high_hits"]:
        words = sorted(set(w for w, _ in r["high_hits"]))
        print(f"[高] 高危套路词 ×{len(r['high_hits'])}｜{'、'.join(words)}")
    if r["uplift_hits"]:
        print(f"[高] 段尾升华句 ×{len(r['uplift_hits'])}（效果自夸不可核查，删）")
        if detail:
            for s in r["uplift_hits"]:
                print(f"    …{s}")
    if r["grammar_hits"]:
        print(f"[中] 语病 ×{len(r['grammar_hits'])}")
        for w, why, fix in r["grammar_hits"]:
            print(f"    「{w}」{why} → {fix}")
    if r["hard_hits"]:
        print(f"[中] 硬声明 ×{len(r['hard_hits'])}（须数据支撑或加限定）")
        if detail:
            for w, ctx in r["hard_hits"]:
                print(f"    {ctx}")
    if r["med_hits"]:
        words = sorted(set(w for w, _ in r["med_hits"]))
        print(f"[低] 低危词密度观察 ×{len(r['med_hits'])}｜{'、'.join(words[:12])}")
        print("    处置：同段出现2次以上必换；全文密度过高按六刀降级")
    if r["dup_hits"]:
        print(f"[提示] 同数据多次出现 ×{len(r['dup_hits'])}（核对口径是否一致）")
        if detail:
            for token, c in r["dup_hits"]:
                print(f"    「{token}」出现{c}次")
    print(f"白名单保护：{r['suppressed']} 处固定提法范围内的命中已抑制，未计入")
    print("─" * 46)

    # 数字保真校验
    rev_idx = args.index("--revised") if "--revised" in args else -1
    if rev_idx >= 0:
        rev_path = args[rev_idx + 1]
        with open(rev_path, encoding="utf-8") as f:
            rev = f.read()
        a, b = numbers_of(text), numbers_of(rev)
        lost = [x for x in a if x not in b]
        gained = [x for x in b if x not in a]
        if not lost and not gained:
            print("数字保真：改前改后数字集合一致 ✓")
        else:
            print("数字保真：发现差异，须人工核对——")
            if lost:
                print("  改后丢失:", "、".join(lost))
            if gained:
                print("  改后新增:", "、".join(gained))
    else:
        print("提示：加 --revised 改后稿.txt 可自动校验数字保真（改稿必用）")
    print("【口径】评分为写作参考值，不承诺通过任何 AI 检测系统；P0 项须人工确认后修改。")


if __name__ == "__main__":
    main()
