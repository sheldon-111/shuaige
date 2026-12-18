# -*- coding: utf-8 -*-
"""
md2docx_gongwen.py — Markdown → DOCX，按 GB/T 9704-2012《党政机关公文格式》排版

用法：
    python md2docx_gongwen.py <输入.md> <输出.docx> [--fallback] [--no-yanju]

参数：
    --fallback   本机缺"方正小标宋简体"时，大标题先用华文中宋占位，缺华文中宋再用黑体（使用前须告知用户）
    --no-yanju   不启用"文末纯日期行 → 成文日期右对齐"推断

排版规格：
    页边距 上37/下35/左28/右26 mm；行距固定值 28 磅
    大标题 方正小标宋简体 22pt 居中；一级标题 黑体 16pt；
    二级标题 楷体_GB2312 16pt；三级标题 仿宋_GB2312 16pt 加粗；
    正文 仿宋_GB2312 16pt，首行缩进 2 字符

Markdown 约定（详见 references/word-export.md）：
    # 标题            大标题
    【红头】××文件     红色小标宋发文机关标志
    【文号】×发〔2026〕15号  发文字号＋红色分隔线
    【签发人】×××      与文号同行右对齐（上行文）
    【密级】／【紧急】  3号黑体顶格
    落款：××单位       署名右对齐
    文末纯日期行       成文日期右空4字
    【抄送】／【印发】  版记（4号仿宋＋分隔线）
    ##/###/####       一/二/三级标题
    抬头字段行          黑体16pt无缩进（会议记录类）

依赖：python-docx（pip install python-docx）
"""
import io
import os
import re
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

FS_SONG = "方正小标宋简体"
HZ_ZSONG = "华文中宋"
HEI = "黑体"
KAI = "楷体_GB2312"
FANG = "仿宋_GB2312"


def resolve_title_font(fallback):
    """大标题字体三级回退：方正小标宋 →（--fallback 时）华文中宋 → 黑体"""
    if not fallback:
        return FS_SONG
    missing = check_fonts_local()
    if missing is not None and HZ_ZSONG not in missing:
        return HZ_ZSONG
    return HEI
KAI = "楷体_GB2312"
FANG = "仿宋_GB2312"
RED = RGBColor(0xFF, 0x00, 0x00)

FIELD_NAMES = [
    "会议时间", "会议地点", "参会人员", "参加人员", "出席", "出席人", "列席", "请假",
    "主持人", "主持", "会议主持", "记录人", "会议议题", "会议内容", "主要内容",
    "时间", "地点", "活动主题", "活动开展情况", "授课人", "党课课题", "课题",
    "工作部署", "主要措施", "会议形式",
]
FIELD_RE = re.compile(r"^(%s)[：:]" % "|".join(FIELD_NAMES))
DATE_RE = re.compile(r"^\d{4}年\d{1,2}月\d{1,2}日$")
MARKER_RE = re.compile(r"^【(红头|文号|密级|紧急|签发人|抄送|印发)】\s*(.*)$")
H1_RE = re.compile(r"^[一二三四五六七八九十]+、")
H2_RE = re.compile(r"^（[一二三四五六七八九十]+）")
H3_RE = re.compile(r"^\d{1,2}[\.．]")
INLINE_BOLD = re.compile(r"\*\*(.+?)\*\*")

SHORT_LINE = 22  # 短行阈值（字）：≤ 则按标题识别


def style_run(run, font, size, bold=False, color=None):
    run.font.name = font
    run.font.size = Pt(size)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), font)
    rfonts.set(qn("w:ascii"), font)
    rfonts.set(qn("w:hAnsi"), font)


def set_line(p, line_pt=28):
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(line_pt)
    pf.space_after = Pt(0)
    pf.space_before = Pt(0)


def set_body_para(p, indent=True, line_pt=28):
    set_line(p, line_pt)
    if indent:
        p.paragraph_format.first_line_indent = Pt(32)  # 2字符（三号字）


def add_inline(p, text, font=FANG, size=16, indent=True):
    """处理 **加粗** 行内样式"""
    set_body_para(p, indent=indent)
    pos = 0
    for m in INLINE_BOLD.finditer(text):
        if m.start() > pos:
            style_run(p.add_run(text[pos:m.start()]), font, size)
        style_run(p.add_run(m.group(1)), font, size, bold=True)
        pos = m.end()
    if pos < len(text):
        style_run(p.add_run(text[pos:]), font, size)
    if not text.strip():
        style_run(p.add_run(""), font, size)


def add_bottom_border(p, color="FF0000", sz=16, space=4):
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))       # 1/8 pt 为单位，16 = 2pt
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    pPr.append(pbdr)


def add_top_border(p, color="auto", sz=6, space=4):
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), str(sz))
    top.set(qn("w:space"), str(space))
    top.set(qn("w:color"), color)
    pbdr.append(top)
    pPr.append(pbdr)


def parse_table_row(line):
    return [c.strip() for c in line.strip().strip("|").split("|")]


def add_field_para(doc, text):
    """抬头行：黑体 16pt，无缩进"""
    p = doc.add_paragraph()
    set_line(p)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    style_run(p.add_run(text), HEI, 16)
    return p


def add_title(doc, text, fallback=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(18)
    font = resolve_title_font(fallback)
    if fallback:
        print(f"（--fallback 生效：大标题使用「{font}」占位）")
    style_run(p.add_run(text), font, 22)
    return p


def add_heading(doc, text, level):
    """level: 1 黑体 / 2 楷体 / 3 仿宋加粗；首行缩进2字符"""
    p = doc.add_paragraph()
    set_body_para(p, indent=True)
    p.paragraph_format.space_before = Pt(6)
    if level == 1:
        style_run(p.add_run(text), HEI, 16)
    elif level == 2:
        style_run(p.add_run(text), KAI, 16)
    else:
        style_run(p.add_run(text), FANG, 16, bold=True)
    return p


def add_fawenhao(doc, wenhao, qianfaren=None):
    """发文字号：居中 3号仿宋；上行文与签发人同行；下加红色分隔线"""
    p = doc.add_paragraph()
    set_line(p)
    if qianfaren:
        p.paragraph_format.left_indent = Mm(5.6)   # 左空一字
        p.paragraph_format.right_indent = Mm(5.6)
        p.paragraph_format.tab_stops.add_tab_stop(Mm(144.8), WD_TAB_ALIGNMENT.RIGHT)
        style_run(p.add_run(" " + wenhao), FANG, 16)
        style_run(p.add_run("\t签发人：" + qianfaren + " "), FANG, 16)
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        style_run(p.add_run(wenhao), FANG, 16)
    p.paragraph_format.space_after = Pt(10)
    add_bottom_border(p, color="FF0000", sz=16)
    return p


def convert(md_path, docx_path, fallback=False, yanju=True):
    with io.open(md_path, "r", encoding="utf-8") as f:
        lines = f.read().split("\n")

    # ---------- 预扫描 ----------
    has_bantou = any(MARKER_RE.match(l.strip()) and MARKER_RE.match(l.strip()).group(1) in ("红头", "文号")
                     for l in lines if l.strip())
    has_luokuan = any(l.strip().startswith("落款：") for l in lines)
    # 版记标记行（不参与"文末"判定）
    is_banji = lambda s: bool(MARKER_RE.match(s)) and MARKER_RE.match(s).group(1) in ("抄送", "印发")
    # 最后一个正文行索引
    last_body = -1
    for idx, l in enumerate(lines):
        s = l.strip()
        if s and not is_banji(s):
            last_body = idx

    # ---------- 文档初始化 ----------
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Mm(37)
    sec.bottom_margin = Mm(35)
    sec.left_margin = Mm(28)
    sec.right_margin = Mm(26)

    normal = doc.styles["Normal"]
    normal.font.name = FANG
    normal.font.size = Pt(16)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FANG)

    # ---------- 逐行转换 ----------
    i = 0
    n = len(lines)
    title_done = False
    first_body_seen = False
    while i < n:
        raw = lines[i]
        line = raw.rstrip()
        s = line.strip()

        if not s:
            i += 1
            continue

        # 分隔线
        if re.fullmatch(r"-{3,}", s):
            i += 1
            continue

        # ---------- 版头／版记标记 ----------
        m = MARKER_RE.match(s)
        if m:
            tag, val = m.group(1), m.group(2).strip()
            if tag == "红头" and val:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(24)
                p.paragraph_format.space_after = Pt(48)  # 标志下空二行
                style_run(p.add_run(val), resolve_title_font(fallback), 44, color=RED)
            elif tag in ("密级", "紧急") and val:
                p = doc.add_paragraph()
                set_line(p)
                style_run(p.add_run(val), HEI, 16)
            elif tag == "文号" and val:
                qianfaren = None
                j = i + 1
                while j < n and not lines[j].strip():
                    j += 1
                if j < n:
                    m2 = MARKER_RE.match(lines[j].strip())
                    if m2 and m2.group(1) == "签发人" and m2.group(2).strip():
                        qianfaren = m2.group(2).strip()
                        i = j
                add_fawenhao(doc, val, qianfaren)
            elif tag == "签发人" and val:
                p = doc.add_paragraph()
                set_line(p)
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                style_run(p.add_run("签发人：" + val), FANG, 16)
            elif tag == "抄送" and val:
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Mm(5.6)
                p.paragraph_format.space_before = Pt(16)
                p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                p.paragraph_format.line_spacing = Pt(22)
                style_run(p.add_run("抄送：" + val), FANG, 14)
                add_top_border(p, color="auto", sz=6)
            elif tag == "印发" and val:
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Mm(5.6)
                p.paragraph_format.right_indent = Mm(5.6)
                p.paragraph_format.tab_stops.add_tab_stop(Mm(144.8), WD_TAB_ALIGNMENT.RIGHT)
                p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                p.paragraph_format.line_spacing = Pt(22)
                parts = re.split(r"\s{2,}", val, maxsplit=1)
                if len(parts) == 2:
                    style_run(p.add_run(" " + parts[0]), FANG, 14)
                    style_run(p.add_run("\t" + parts[1] + " "), FANG, 14)
                else:
                    style_run(p.add_run(" " + val), FANG, 14)
                add_bottom_border(p, color="auto", sz=6)
            i += 1
            continue

        # ---------- 落款 / 成文日期 / 附件说明 ----------
        if s.startswith("落款："):
            p = doc.add_paragraph()
            set_line(p)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.right_indent = Pt(32)   # 署名右空约2字
            p.paragraph_format.space_before = Pt(16)
            style_run(p.add_run(s[len("落款："):].strip()), FANG, 16)
            i += 1
            continue

        if s.startswith("附件：") or s.startswith("（附件："):
            p = doc.add_paragraph()
            set_line(p)
            p.paragraph_format.left_indent = Pt(32)
            p.paragraph_format.space_before = Pt(10)
            style_run(p.add_run(s), FANG, 16)
            i += 1
            continue

        if DATE_RE.match(s):
            is_chengwen = (
                yanju and i == last_body and (has_luokuan or has_bantou)
            )
            if is_chengwen:
                p = doc.add_paragraph()
                set_line(p)
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.right_indent = Pt(64)  # 右空4字
                p.paragraph_format.space_before = Pt(6)
                style_run(p.add_run(s), FANG, 16)
            else:
                add_field_para(doc, s)  # 非文末日期 → 抬头（黑体，居左）
            i += 1
            continue

        # ---------- 表格 ----------
        if s.startswith("|"):
            header = parse_table_row(lines[i])
            i += 1
            if i < n and re.fullmatch(r"\|[\s:\-|]+\|", lines[i].strip()):
                i += 1
            rows = []
            while i < n and lines[i].strip().startswith("|"):
                rows.append(parse_table_row(lines[i]))
                i += 1
            ncol = len(header)
            table = doc.add_table(rows=1, cols=ncol)
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            hdr = table.rows[0].cells
            for c, txt in enumerate(header):
                hdr[c].text = ""
                pp = hdr[c].paragraphs[0]
                pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                rr = pp.add_run(txt.replace("**", ""))
                style_run(rr, HEI, 12, bold=True)
                pp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                pp.paragraph_format.line_spacing = Pt(18)
            for row in rows:
                cells = table.add_row().cells
                for c in range(ncol):
                    txt = row[c] if c < len(row) else ""
                    cells[c].text = ""
                    pp = cells[c].paragraphs[0]
                    rr = pp.add_run(txt.replace("**", ""))
                    style_run(rr, FANG, 12)
                    pp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                    pp.paragraph_format.line_spacing = Pt(18)
            doc.add_paragraph()
            continue

        # ---------- Markdown 标题 ----------
        if s.startswith("#"):
            level = len(s) - len(s.lstrip("#"))
            text = s.lstrip("#").strip()
            if not title_done and level == 1:
                p = add_title(doc, text, fallback)
                if has_bantou:
                    p.paragraph_format.space_before = Pt(40)  # 红线下空二行
                title_done = True
            else:
                # 约定：## → 一级（黑体）；### → 二级（楷体）；#### 及更深 → 三级（仿宋加粗）
                lv = 1 if level == 2 else (2 if level == 3 else 3)
                add_heading(doc, text, lv)
            i += 1
            continue

        # ---------- 引用 ----------
        if s.startswith(">"):
            text = s.lstrip(">").strip()
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(32)
            set_body_para(p, indent=False)
            add_inline(p, text, FANG, 16, indent=False)
            i += 1
            continue

        # ---------- 列表 ----------
        m = re.match(r"^([-*]|\d+\.)\s+(.*)$", s)
        if m:
            text = ("- " if m.group(1) in ("-", "*") else m.group(1) + " ") + m.group(2)
            p = doc.add_paragraph()
            add_inline(p, text, FANG, 16, indent=False)
            p.paragraph_format.left_indent = Pt(32)
            i += 1
            continue

        # ---------- 抬头字段行（黑体，无缩进） ----------
        if FIELD_RE.match(s):
            add_field_para(doc, s)
            i += 1
            continue

        # ---------- 短行标题识别（记录类材料惯例） ----------
        if len(s) <= SHORT_LINE:
            if H1_RE.match(s):
                add_heading(doc, s, 1)
                i += 1
                continue
            if H2_RE.match(s):
                add_heading(doc, s, 2)
                i += 1
                continue
            if H3_RE.match(s):
                add_heading(doc, s, 3)
                i += 1
                continue

        # ---------- 主送机关（标题后首个以全角冒号结尾的非字段行） ----------
        if title_done and not first_body_seen and s.endswith("：") and len(s) > 2:
            p = doc.add_paragraph()
            set_line(p)
            p.paragraph_format.space_before = Pt(8)
            style_run(p.add_run(s), FANG, 16)
            first_body_seen = True
            i += 1
            continue

        # ---------- 普通正文 ----------
        p = doc.add_paragraph()
        add_inline(p, s)
        first_body_seen = True
        i += 1
        continue

    doc.save(docx_path)
    print("OK ->", docx_path)
    report_font_status(fallback)


def check_fonts_local():
    """检测本机字体目录，返回缺失字体名列表（尽力而为，非 Windows 环境跳过）"""
    missing = []
    fonts_dir = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    if not os.path.isdir(fonts_dir):
        return None  # 无法检测
    try:
        lower = " ".join(os.listdir(fonts_dir)).lower()
    except OSError:
        return None
    checks = [
        (FS_SONG, ["小标宋", "xiaobiaosong"]),
        (FANG, ["仿宋_gb2312", "fangsong_gb2312"]),
        (KAI, ["楷体_gb2312", "kaiti_gb2312"]),
        (HEI, ["simhei", "黑体"]),
    ]
    for font, keys in checks:
        if not any(k in lower for k in keys):
            missing.append(font)
    return missing


def report_font_status(fallback):
    missing = check_fonts_local()
    if missing is None:
        return
    if not missing:
        print("字体检查：常用公文字体均在本机字体目录中找到。")
        return
    print("⚠ 字体警告：以下字体未在本机字体目录中找到：")
    for f in missing:
        print("  - " + f)
    print("  文档已按标准字体名写入（装有该字体的机器上打开即正常显示）。")
    if FS_SONG in missing and not fallback:
        print("  大标题可加 --fallback 参数：优先用华文中宋占位，本机也没有华文中宋时用黑体（请先与用户确认，勿静默替换）。")


def main():
    args = [a for a in sys.argv[1:]]
    fallback = "--fallback" in args
    yanju = "--no-yanju" not in args
    no_check = "--no-check" in args
    args = [a for a in args if not a.startswith("--")]
    if len(args) < 2:
        print("用法: python md2docx_gongwen.py <输入.md> <输出.docx> [--fallback] [--no-yanju] [--no-check]")
        sys.exit(2)
    convert(args[0], args[1], fallback=fallback, yanju=yanju)
    if not no_check:
        code = self_check(args[1])
        sys.exit(code if code else 0)


def self_check(docx_path):
    """转换后自动质检（同一进程，省一次 Python 启动与一轮工具调用）"""
    try:
        import importlib.util
        checker = os.path.join(os.path.dirname(os.path.abspath(__file__)), "check_docx_gongwen.py")
        spec = importlib.util.spec_from_file_location("check_docx_gongwen", checker)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        print("---- 自动质检 ----")
        return mod.check_docx(docx_path)
    except Exception as e:
        print("（自动质检不可用：%s。可单独运行 check_docx_gongwen.py 复核）" % e)
        return 0


if __name__ == "__main__":
    main()
