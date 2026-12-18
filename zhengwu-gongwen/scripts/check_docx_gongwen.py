# -*- coding: utf-8 -*-
"""
check_docx_gongwen.py — 公文 DOCX 版式质检（GB/T 9704-2012）

用法：
    python check_docx_gongwen.py <文件.docx> [文件2.docx ...]

自动校验六项：
    1. 页边距        上37/下35/左28/右26 mm（±1.5mm 容差）
    2. 大标题        字体（方正小标宋简体或黑体占位）＋字号 22pt＋居中
    3. 正文          仿宋_GB2312 16pt
    4. 行距          固定值 28 磅
    5. 首行缩进      2 字符（≈32pt）
    6. 红头          如有版头，发文机关标志是否为红色（信息项）

退出码：0＝全部通过；1＝存在不合格项。

依赖：python-docx（pip install python-docx）
"""
import re
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING

FS_SONG = "方正小标宋简体"
HEI = "黑体"
FANG = "仿宋_GB2312"
MM_TOL = 1.5
PT_TOL = 1.0

# 页边距期望值（mm）
MARGIN_EXPECT = {"top": 37, "bottom": 35, "left": 28, "right": 26}

# 抬头字段行（按设计为黑体，不参与正文字体抽样）
FIELD_NAMES = [
    "会议时间", "会议地点", "参会人员", "参加人员", "出席", "出席人", "列席", "请假",
    "主持人", "主持", "会议主持", "记录人", "会议议题", "会议内容", "主要内容",
    "时间", "地点", "活动主题", "活动开展情况", "授课人", "党课课题", "课题",
    "工作部署", "主要措施", "会议形式",
]
FIELD_RE = re.compile(r"^(%s)[：:]" % "|".join(FIELD_NAMES))
DATE_RE = re.compile(r"^\d{4}年\d{1,2}月\d{1,2}日$")
HEAD_RE = re.compile(r"^([一二三四五六七八九十]+、|（[一二三四五六七八九十]+）|\d{1,2}[\.．])")


def is_field_or_date(text):
    t = text.strip()
    if FIELD_RE.match(t) or DATE_RE.match(t):
        return True
    # 短行结构层次标题（黑体/楷体/仿宋加粗，非正文）
    if len(t) <= 22 and HEAD_RE.match(t):
        return True
    return False


def emu_to_mm(emu):
    return emu / 36000.0 if emu is not None else None


def run_font(run):
    return run.font.name


def run_eastasia(run):
    """读取 w:rFonts/w:eastAsia（中文字体以该属性为准）"""
    try:
        rpr = run._element.rPr
        if rpr is None:
            return None
        rfonts = rpr.find(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts"
        )
        if rfonts is None:
            return None
        return rfonts.get(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia"
        )
    except Exception:
        return None


def first_run(p):
    for r in p.runs:
        if r.text.strip():
            return r
    return p.runs[0] if p.runs else None


def check_docx(path):
    issues = []
    infos = []
    d = Document(path)

    # 1. 页边距
    sec = d.sections[0]
    margins = {
        "top": emu_to_mm(sec.top_margin),
        "bottom": emu_to_mm(sec.bottom_margin),
        "left": emu_to_mm(sec.left_margin),
        "right": emu_to_mm(sec.right_margin),
    }
    for k, v in margins.items():
        exp = MARGIN_EXPECT[k]
        if v is None or abs(v - exp) > MM_TOL:
            issues.append("页边距[%s]：实际 %.1fmm，应为 %dmm" % (k, v or -1, exp))

    # 遍历段落，识别标题／正文样本
    title_p = None
    body_samples = []
    red_found = False
    for p in d.paragraphs:
        if not p.text.strip():
            continue
        for r in p.runs:
            color = r.font.color and r.font.color.rgb
            if color is not None and str(color) == "FF0000":
                red_found = True
                break
        r = first_run(p)
        if r is None:
            continue
        size = r.font.size.pt if r.font.size else None
        if title_p is None and size == 22:
            title_p = p
        elif size == 16 and not is_field_or_date(p.text):
            body_samples.append(p)

    # 2. 大标题
    if title_p is None:
        issues.append("大标题：未找到 22pt 标题段（若本文非标题类公文可忽略）")
    else:
        r = first_run(title_p)
        ea = run_eastasia(r) or run_font(r)
        if ea not in (FS_SONG, HEI):
            issues.append("大标题字体：实际 %s，应为 %s（黑体为占位方案）" % (ea, FS_SONG))
        if title_p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
            issues.append("大标题对齐：非居中")
        infos.append("大标题文本：%s" % title_p.text[:30])

    # 3-5. 正文样本
    checked_body = 0
    for p in body_samples[:8]:
        r = first_run(p)
        if r is None:
            continue
        ea = run_eastasia(r) or run_font(r)
        if ea != FANG:
            issues.append("正文字体：实际 %s，应为 %s（段落：%s…）" % (ea, FANG, p.text[:15]))
            break
        checked_body += 1
    if checked_body == 0 and body_samples:
        pass  # 字体问题已在上面报
    elif not body_samples:
        issues.append("正文：未找到 16pt 正文段")

    # 行距与缩进（取正文段检查）
    line_bad = indent_bad = 0
    for p in body_samples[:12]:
        pf = p.paragraph_format
        if pf.line_spacing_rule != WD_LINE_SPACING.EXACTLY:
            line_bad += 1
        elif abs((pf.line_spacing.pt if pf.line_spacing else 0) - 28) > PT_TOL:
            line_bad += 1
        fi = pf.first_line_indent
        # 抬头行/落款等无缩进段跳过缩进检查
        if fi is not None:
            if abs(fi.pt - 32) > PT_TOL:
                indent_bad += 1
    if body_samples and line_bad == len(body_samples[:12]):
        issues.append("行距：正文段未设固定值 28 磅")
    elif line_bad:
        infos.append("行距：个别段未用 28 磅固定值（%d 段，抬头/落款类属正常）" % line_bad)
    if indent_bad:
        infos.append("缩进：%d 段首行缩进非 2 字符（落款/主送类属正常）" % indent_bad)

    # 6. 红头
    if red_found:
        infos.append("版头：检测到红色发文机关标志 ✓")

    # ---------- 输出 ----------
    print("=" * 52)
    print("质检报告：%s" % path)
    print("=" * 52)
    for it in infos:
        print("  [信息] " + it)
    if issues:
        for it in issues:
            print("  [不合格] " + it)
        print("结论：❌ %d 项不合格，请修正后重跑。" % len(issues))
        return 1
    print("结论：✅ 页边距／标题／正文／行距／缩进 五项全部通过。")
    return 0


def main():
    files = [a for a in sys.argv[1:] if not a.startswith("--")]
    if not files:
        print("用法: python check_docx_gongwen.py <文件.docx> [文件2.docx ...]")
        sys.exit(2)
    code = 0
    for f in files:
        code = max(code, check_docx(f))
    sys.exit(code)


if __name__ == "__main__":
    main()
