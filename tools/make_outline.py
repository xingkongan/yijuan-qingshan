# -*- coding: utf-8 -*-
"""生成《一卷青山》思政汇报一页提纲（docx）。"""
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = r"E:\dsh-游戏\qingshan\一卷青山-汇报提纲.docx"

HEAD = "微软雅黑"
BODY = "宋体"
INK = "1E2A22"
GREEN = "2F5D46"
MUTED = "6B7A70"


def set_run(run, name, size, bold=False, color=INK, spacing=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    rPr = run._element.get_or_add_rPr()
    rPr.rFonts.set(qn("w:eastAsia"), name)
    if spacing is not None:
        run._element.get_or_add_rPr().append(_spacing(spacing))


def _spacing(twips):
    el = OxmlElement("w:spacing")
    el.set(qn("w:val"), str(twips))
    return el


def para(doc, text="", size=9.7, bold=False, color=INK, before=0, after=2,
         line=1.10, name=BODY, indent=0, hanging=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if indent:
        pf.left_indent = Cm(indent)
    if hanging:
        pf.first_line_indent = Cm(-hanging)
    if text:
        set_run(p.add_run(text), name, size, bold, color)
    return p


def heading(doc, text, before=8, after=3):
    p = para(doc, text, size=11, bold=True, color=GREEN, before=before, after=after, name=HEAD)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), "B9CDBE")
    pBdr.append(bottom)
    pPr.append(pBdr)
    return p


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def cell_margins(table, top=28, bottom=28, left=82, right=82):
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement("w:" + side)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)


def borders(table, color="C9D8CD"):
    tblPr = table._tbl.tblPr
    bd = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + side)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        bd.append(el)
    tblPr.append(bd)


def set_grid(t, widths):
    tbl = t._tbl
    tblW = tbl.tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tbl.tblPr.append(tblW)
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(int(sum(widths) * 566.93)))
    grid = tbl.tblGrid
    for gc in list(grid.findall(qn("w:gridCol"))):
        grid.remove(gc)
    for w in widths:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(w * 566.93)))
        grid.append(gc)


def table(doc, widths, rows, header=True, size=8.8, first_bold=False, after=3):
    t = doc.add_table(rows=len(rows), cols=len(widths))
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    t.autofit = False
    set_grid(t, widths)
    borders(t)
    cell_margins(t)
    for i, row in enumerate(rows):
        for j, text in enumerate(row):
            cell = t.cell(i, j)
            cell.width = Cm(widths[j])
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            is_head = header and i == 0
            set_run(p.add_run(text), HEAD if is_head else BODY, size,
                    bold=is_head or (first_bold and j == 0),
                    color="FFFFFF" if is_head else INK)
            if is_head:
                shade(cell, "2F5D46")
        for j in range(len(widths)):
            t.cell(i, j).width = Cm(widths[j])
    # 表后留白
    para(doc, "", size=2, after=after)
    return t


doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(1.35)
sec.bottom_margin = Cm(1.2)
sec.left_margin = Cm(1.5)
sec.right_margin = Cm(1.5)

normal = doc.styles["Normal"]
normal.font.name = BODY
normal.font.size = Pt(9)
normal.element.rPr.rFonts.set(qn("w:eastAsia"), BODY)

# ── 标题
p = para(doc, "一卷青山", size=22, bold=True, color=GREEN, after=1, line=1.0, name=HEAD)
set_run(p.add_run("　"), HEAD, 20)
p = para(doc, "《人与自然和谐共生：生态文明建设的中国方案》小组汇报 · 一页提纲 · 约 12 分钟",
         size=9, color=MUTED, after=8, line=1.0)

# ── 一句话
heading(doc, "一句话立意", before=2)
para(doc, "这卷画不讲“要保护环境”。它让人亲手治一次：水引多了土会返白，树挤了会把河抽干，满纸铺满反倒没地方站人。"
          "“度”不靠台词说，靠规则逼出来。", after=1)

heading(doc, "开场 40 秒（可照读）")
para(doc, "这片山是荒的，河是断的。要是把它交给你，你先引水，还是先种树？——先别答。"
          "我们做了一个能上手的东西：四分钟，三枚印，看你能不能把这卷画治活。", after=1)

# ── 节奏
heading(doc, "汇报节奏（12 分钟；★ 为可砍，压到 9 分钟）")
table(doc, [2.6, 1.85, 13.55], [
    ["时间", "环节", "做什么 / 说什么"],
    ["0:00–1:30", "开场", "放一张褪色的山水，只问一句：“这片荒山归你治，先引水还是先种树？”不等人答，直接展卷。"],
    ["1:30–6:00", "展卷", "请一位同学上手，主讲同声解画。第二幕他第一次把土浇白时停三秒——这就是“过犹不及”。"],
    ["6:00–8:30", "解画", "三印＝治水、治山、治人；留白＝承载力；返荒可逆但留疤；“停手也算落笔”。"],
    ["8:30–11:00", "中国方案★", "责任、空间、总量、价值四条线，每线一个制度加一个案例，别铺开讲。"],
    ["11:00–12:00", "收束", "“人不负青山，青山定不负人。”补一句：现实没有“重开第三幕”。"],
])

# ── 映射
heading(doc, "画里的规则 → 理论", before=5)
table(doc, [5.0, 4.55, 8.45], [
    ["画中规则", "现实对应", "理论落点"],
    ["三枚印：引水、种树、点灯", "治水、治山、治人是一件事", "山水林田湖草沙是生命共同体，不能单打一"],
    ["水引过头，低地泛白成盐碱", "大水漫灌式的过度治理", "尊重自然规律，过犹不及"],
    ["树过密，抽干地下水，河面变窄", "只盯一个指标冲刺（绿化率）", "系统治理，单一指标代替不了全局"],
    ["覆盖超过九成，判“画死了”", "生态空间被占满", "留白即承载力，划定并严守生态红线"],
    ["返荒可逆，但留下一道更淡的青", "修复有成本，原貌回不去", "保护优先、自然恢复为主"],
    ["“停手也算落笔”", "休养生息、封育", "休渔禁渔、退耕还林还草"],
])

# ── 中国方案
heading(doc, "中国方案：四条线")
table(doc, [2.85, 15.15], [
    ["抓手", "制度与案例（引用前按最新公开文件核对）"],
    ["责任到人", "河长制（2016）、林长制（2020）：一条河一个名字一个人"],
    ["空间约束", "生态保护红线、国家公园（2021 年首批 5 个）：先划出不许动的地方"],
    ["总量约束", "双碳：2030 年前碳达峰，2060 年前碳中和"],
    ["价值实现", "生态产品价值实现机制、GEP 核算（2021）；浙江余村、塞罕坝"],
])

# ── 分工
heading(doc, "小组分工（5 人；人少就一人兼两职）")
table(doc, [3.4, 3.9, 4.0, 3.7, 2.2], [
    ["主讲·展卷", "理论", "案例", "技术", "视觉"],
    ["控场、边玩边讲、答疑", "概念与文献：二十大报告、《之江新语》", "余村、塞罕坝、长江禁渔", "单文件 HTML、旁白、录屏备份", "投屏联调"],
])

# ── 兜底
heading(doc, "三处兜底")
for line in [
    "设备：单文件离线可跑，另备 90 秒录屏；投屏一挂就播片子，不停场。",
    "玩崩：同学第三幕被判“画死了”，接住——这正是设计要你经历的失败；按 0 让它自己演完。",
    "质疑“太简化”：承认只保留三条因果——过犹不及、留白即承载力、可逆但留疤，其余交给讲解。",
]:
    p = para(doc, "· " + line, size=9.3, after=2, indent=0.34, hanging=0.34)

doc.save(OUT)
print("SAVED", OUT, os.path.getsize(OUT))
