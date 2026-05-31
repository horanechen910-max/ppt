# -*- coding: utf-8 -*-
"""
《模切行业精益生产工程培训课程》PPT 生成脚本
从模切工程师视角讲解精益五大原则与八大浪费。
依赖: python-pptx
运行: python3 generate_ppt.py
输出: 模切行业精益生产工程培训课程.pptx
"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---------------------------------------------------------------- 主题配色
NAVY   = RGBColor(0x1F, 0x3A, 0x5F)   # 主色 深蓝
TEAL   = RGBColor(0x0E, 0x7C, 0x86)   # 辅色 青
ORANGE = RGBColor(0xE8, 0x83, 0x3A)   # 强调 橙
GREEN  = RGBColor(0x2E, 0x8B, 0x57)   # 改善 绿
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
DARK   = RGBColor(0x26, 0x30, 0x3B)   # 正文深灰
GRAY   = RGBColor(0x5A, 0x66, 0x75)   # 次要灰

CORE_BG = RGBColor(0xEE, 0xF2, 0xF7)  # 核心内容底
CASE_BG = RGBColor(0xFF, 0xF4, 0xEA)  # 案例底
IMPR_BG = RGBColor(0xEA, 0xF4, 0xEC)  # 改善动作底
Q_BG    = RGBColor(0xE7, 0xF0, 0xF2)  # 思考题底
CARD_BG = RGBColor(0xF6, 0xF8, 0xFA)  # 通用卡片底

FONT = "微软雅黑"

# 16:9
EMU_W, EMU_H = Inches(13.333), Inches(7.5)

prs = Presentation()
prs.slide_width = EMU_W
prs.slide_height = EMU_H
BLANK = prs.slide_layouts[6]


# ---------------------------------------------------------------- 基础工具
def set_typeface(run, font=FONT):
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", font)


def style_run(run, size, bold=False, color=DARK, font=FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font
    set_typeface(run, font)


def no_shadow(shape):
    try:
        shape.shadow.inherit = False
    except Exception:
        pass


def add_rect(slide, l, t, w, h, fill, rounded=False, line=None, line_w=1.0):
    shp_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shp_type, Inches(l), Inches(t), Inches(w), Inches(h))
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_w)
    no_shadow(shp)
    return shp


def add_text(slide, l, t, w, h, paras, anchor=MSO_ANCHOR.TOP, wrap=True):
    """paras: list of dicts {text, size, bold, color, align, bullet, space_after, line}"""
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = p.get("align", PP_ALIGN.LEFT)
        if p.get("space_after") is not None:
            para.space_after = Pt(p["space_after"])
        if p.get("space_before") is not None:
            para.space_before = Pt(p["space_before"])
        if p.get("line"):
            para.line_spacing = p["line"]
        prefix = "▸  " if p.get("bullet") else ""
        run = para.add_run()
        run.text = prefix + p["text"]
        style_run(run, p.get("size", 14), p.get("bold", False), p.get("color", DARK))
    return tb


def add_pill(slide, l, t, text, fill, w=1.45, h=0.40, size=13):
    shp = add_rect(slide, l, t, w, h, fill, rounded=True)
    tf = shp.text_frame
    tf.word_wrap = False
    tf.margin_top = Pt(1); tf.margin_bottom = Pt(1)
    tf.margin_left = Pt(2); tf.margin_right = Pt(2)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = text
    style_run(r, size, True, WHITE)
    return shp


# ---------------------------------------------------------------- 页眉 / 页脚
def header(slide, page, kicker, title):
    add_rect(slide, 0, 0, 13.333, 1.08, NAVY)
    add_rect(slide, 0, 1.08, 13.333, 0.07, ORANGE)
    if kicker:
        add_text(slide, 0.55, 0.13, 9.0, 0.30,
                 [{"text": kicker, "size": 11.5, "bold": True, "color": ORANGE}])
    add_text(slide, 0.55, 0.40, 10.5, 0.62,
             [{"text": title, "size": 24, "bold": True, "color": WHITE}],
             anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, 11.0, 0.0, 2.0, 1.08,
             [{"text": "%02d / 22" % page, "size": 13, "bold": True,
               "color": RGBColor(0xC7, 0xD3, 0xE0), "align": PP_ALIGN.RIGHT}],
             anchor=MSO_ANCHOR.MIDDLE)


def footer_image(slide, image):
    add_text(slide, 0.55, 6.92, 12.2, 0.42,
             [{"text": "配图建议：" + image, "size": 11, "bold": False, "color": GRAY}],
             anchor=MSO_ANCHOR.MIDDLE)


def set_notes(slide, note, image):
    tf = slide.notes_slide.notes_text_frame
    tf.text = "【讲师备注】\n" + note + "\n\n【配图建议】\n" + image


# ---------------------------------------------------------------- 卡片块
def block(slide, l, t, w, h, label, accent, fill, content):
    """content: list -> 项目符号; str -> 段落"""
    add_rect(slide, l, t, w, h, fill, rounded=True)
    add_rect(slide, l, t + 0.12, 0.10, h - 0.24, accent)  # 左侧色条
    add_pill(slide, l + 0.22, t - 0.20, label, accent, w=1.45, h=0.40)
    paras = []
    if isinstance(content, str):
        paras.append({"text": content, "size": 14, "color": DARK, "line": 1.18})
    else:
        for it in content:
            paras.append({"text": it, "size": 13.5, "color": DARK,
                          "bullet": True, "space_after": 5, "line": 1.1})
    add_text(slide, l + 0.34, t + 0.30, w - 0.55, h - 0.42, paras,
             anchor=MSO_ANCHOR.MIDDLE if isinstance(content, str) else MSO_ANCHOR.TOP)


# ---------------------------------------------------------------- 内容页 (三区)
def content_slide(page, kicker, title, blockA, blockB, question, image, note):
    """blockA / blockB = (label, accent, fill, content) ; question = str"""
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, page, kicker, title)

    block(s, 0.55, 1.42, 12.23, 1.78, *blockA)
    block(s, 0.55, 3.42, 12.23, 1.78, *blockB)

    # 思考题
    add_rect(s, 0.55, 5.42, 12.23, 1.22, Q_BG, rounded=True)
    add_rect(s, 0.55, 5.54, 0.10, 0.98, TEAL)
    add_pill(s, 0.77, 5.22, "思考题", TEAL, w=1.45, h=0.40)
    add_text(s, 0.95, 5.58, 11.6, 0.95,
             [{"text": question, "size": 14.5, "bold": True, "color": NAVY, "line": 1.15}],
             anchor=MSO_ANCHOR.MIDDLE)

    footer_image(s, image)
    set_notes(s, note, image)
    return s


# ================================================================ P1 封面
def cover():
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, NAVY)
    add_rect(s, 0, 0, 0.45, 7.5, ORANGE)
    add_rect(s, 0, 5.0, 13.333, 0.06, TEAL)
    add_text(s, 1.0, 0.75, 11.5, 0.5,
             [{"text": "LEAN PRODUCTION · DIE-CUTTING", "size": 13, "bold": True,
               "color": ORANGE}])
    add_text(s, 1.0, 1.95, 11.5, 2.0,
             [{"text": "模切行业精益生产工程培训课程", "size": 42, "bold": True,
               "color": WHITE}], anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, 1.0, 3.95, 11.5, 0.8,
             [{"text": "从工程师视角理解五大原则与八大浪费", "size": 22, "bold": False,
               "color": RGBColor(0xC7, 0xD3, 0xE0)}])
    add_text(s, 1.0, 5.35, 11.5, 1.4,
             [{"text": "培训对象：模切工艺工程师 ｜ 工程主管 ｜ 生产主管 ｜ 品质工程师",
               "size": 15, "bold": False, "color": WHITE, "space_after": 8},
              {"text": "聚焦：工艺 · 成本 · 良率 · 效率 · 异常改善",
               "size": 15, "bold": True, "color": ORANGE}])
    s.notes_slide.notes_text_frame.text = (
        "【讲师备注】\n开场用1分钟说明：本课程不讲空理论，所有概念都对应模切现场。"
        "请学员准备一个自己产线上的真实异常，课程最后分组讨论。")


# ================================================================ 概览卡片页
def overview_slide(page, kicker, title, items, cols, intro, note, image):
    """items: list of (序号, 名称, 一句话)"""
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, page, kicker, title)
    if intro:
        add_text(s, 0.55, 1.30, 12.2, 0.5,
                 [{"text": intro, "size": 14.5, "bold": True, "color": GRAY}])
    n = len(items)
    rows = (n + cols - 1) // cols
    top0 = 2.05
    gap_x, gap_y = 0.28, 0.30
    card_w = (12.23 - gap_x * (cols - 1)) / cols
    avail_h = 6.55 - top0
    card_h = (avail_h - gap_y * (rows - 1)) / rows
    palette = [NAVY, TEAL, ORANGE, GREEN]
    for idx, (num, name, desc) in enumerate(items):
        r, c = divmod(idx, cols)
        l = 0.55 + c * (card_w + gap_x)
        t = top0 + r * (card_h + gap_y)
        accent = palette[idx % len(palette)]
        add_rect(s, l, t, card_w, card_h, CARD_BG, rounded=True, line=RGBColor(0xDD, 0xE4, 0xEC))
        add_rect(s, l, t, card_w, 0.12, accent)
        add_text(s, l + 0.18, t + 0.18, 0.9, 0.55,
                 [{"text": num, "size": 26, "bold": True, "color": accent}])
        add_text(s, l + 0.18, t + 0.74, card_w - 0.36, 0.5,
                 [{"text": name, "size": 16.5, "bold": True, "color": NAVY}])
        add_text(s, l + 0.18, t + 1.24, card_w - 0.36, card_h - 1.3,
                 [{"text": desc, "size": 12.5, "color": DARK, "line": 1.12}])
    footer_image(s, image)
    set_notes(s, note, image)
    return s


# ================================================================ P19 矩阵表
def matrix_slide():
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, 19, "工艺决策 · 选型", "模切工艺路线选择矩阵")
    headers = ["工艺路线", "订单数量", "单小时产能", "模具费用", "换型时间",
               "良率", "操作难度", "品质稳定性", "适用形态", "加工尺寸范围"]
    data = [
        ["圆刀模切", "大批量", "高", "中", "中", "高", "中", "高", "卷料连续件", "中小件"],
        ["平刀模切", "中小批量", "中低", "低", "快", "中", "低", "中", "片/卷料", "中大件灵活"],
        ["手动冲压", "打样/极小批", "低", "低", "快", "波动大", "低", "低", "单片/打样", "小件"],
        ["高速冲压", "超大批量", "极高", "高", "长", "高", "高", "高", "金属五金件", "中小精密"],
        ["自动冲压", "大批量", "高", "中高", "中", "高", "中", "高", "卷料自动送", "中小件"],
        ["全半断", "中大批量", "中高", "中", "中", "中高", "中", "中", "不干胶/多层", "中小件"],
        ["自动立切", "大批量", "高", "中", "中", "高", "中", "高", "泡棉/厚料", "小件精密"],
        ["切片分切", "配套工序", "高", "低", "快", "高", "低", "高", "卷材分条", "按宽度定"],
        ["复合圆刀", "大批量", "高", "高", "长", "中高", "高", "中高", "多层复合", "中小件"],
    ]
    rows = len(data) + 1
    cols = len(headers)
    left, top, width, height = Inches(0.4), Inches(1.35), Inches(12.53), Inches(5.05)
    tbl_shape = s.shapes.add_table(rows, cols, left, top, width, height)
    table = tbl_shape.table
    # 列宽
    first = Inches(1.45)
    rest = int((Inches(12.53) - first) / (cols - 1))
    table.columns[0].width = first
    for c in range(1, cols):
        table.columns[c].width = rest
    # 行高
    table.rows[0].height = Inches(0.55)
    for r in range(1, rows):
        table.rows[r].height = Inches(0.5)
    # 关闭默认样式条带, 手动着色
    def fill_cell(cell, color):
        cell.fill.solid()
        cell.fill.fore_color.rgb = color

    def cell_text(cell, text, size, bold, color, align=PP_ALIGN.CENTER):
        cell.margin_left = Pt(3); cell.margin_right = Pt(3)
        cell.margin_top = Pt(1); cell.margin_bottom = Pt(1)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run(); run.text = text
        style_run(run, size, bold, color)

    for c, h in enumerate(headers):
        cell = table.cell(0, c)
        fill_cell(cell, NAVY)
        cell_text(cell, h, 9.5, True, WHITE)
    for r, row in enumerate(data, start=1):
        band = RGBColor(0xF1, 0xF5, 0xF9) if r % 2 else WHITE
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            if c == 0:
                fill_cell(cell, RGBColor(0xE3, 0xEA, 0xF2))
                cell_text(cell, val, 10, True, NAVY, align=PP_ALIGN.LEFT)
            else:
                fill_cell(cell, band)
                cell_text(cell, val, 9.5, False, DARK)
    add_text(s, 0.4, 6.5, 12.5, 0.45,
             [{"text": "选型口诀：先按「订单量 + 精度要求 + 交期」做粗筛，再算「模具费 + 单价 + 良率损失」的综合成本，最后才看操作难度与现有设备匹配度。",
               "size": 11.5, "bold": True, "color": TEAL, "line": 1.1}])
    set_notes(s,
              "逐列解释维度含义；强调没有最优工艺，只有最匹配订单的工艺。"
              "可让学员用本表对最近一个订单做一次选型复盘。",
              "本张对比表本身即为最佳配图；可叠加一条「订单量 vs 综合成本」交叉曲线辅助说明。")
    return s


# ================================================================ P20 改善闭环
def loop_slide():
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, 20, "方法论 · 闭环", "工程师改善闭环")
    add_text(s, 0.55, 1.30, 12.2, 0.5,
             [{"text": "把一次性的「救火」变成可复制的「标准」——缺任何一环，改善都会回退。",
               "size": 14.5, "bold": True, "color": GRAY}])
    steps = [
        ("1", "异常发现", "现场/数据触发"),
        ("2", "数据确认", "用事实而非感觉"),
        ("3", "原因分析", "5Why + 鱼骨"),
        ("4", "DOE验证", "锁定关键参数"),
        ("5", "标准固化", "写进SOP/参数表"),
        ("6", "培训复制", "推广到同类机型"),
        ("7", "持续追踪", "看趋势防回退"),
    ]
    n = len(steps)
    gap = 0.16
    card_w = (12.23 - gap * (n - 1)) / n
    top = 2.55
    card_h = 1.95
    palette = [NAVY, TEAL]
    for i, (num, name, desc) in enumerate(steps):
        l = 0.55 + i * (card_w + gap)
        accent = palette[i % 2]
        add_rect(s, l, top, card_w, card_h, CARD_BG, rounded=True, line=RGBColor(0xDD, 0xE4, 0xEC))
        circ = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(l + card_w / 2 - 0.28),
                                  Inches(top + 0.18), Inches(0.56), Inches(0.56))
        circ.fill.solid(); circ.fill.fore_color.rgb = accent
        circ.line.fill.background(); no_shadow(circ)
        cp = circ.text_frame.paragraphs[0]; cp.alignment = PP_ALIGN.CENTER
        cr = cp.add_run(); cr.text = num; style_run(cr, 18, True, WHITE)
        add_text(s, l + 0.04, top + 0.86, card_w - 0.08, 0.5,
                 [{"text": name, "size": 13.5, "bold": True, "color": NAVY,
                   "align": PP_ALIGN.CENTER}])
        add_text(s, l + 0.06, top + 1.30, card_w - 0.12, 0.6,
                 [{"text": desc, "size": 10.5, "color": GRAY,
                   "align": PP_ALIGN.CENTER, "line": 1.05}])
        if i < n - 1:
            add_text(s, l + card_w - 0.02, top + 0.55, gap + 0.06, 0.5,
                     [{"text": "›", "size": 22, "bold": True, "color": ORANGE,
                       "align": PP_ALIGN.CENTER}])
    # 思考题
    add_rect(s, 0.55, 5.05, 12.23, 1.15, Q_BG, rounded=True)
    add_rect(s, 0.55, 5.17, 0.10, 0.91, TEAL)
    add_pill(s, 0.77, 4.85, "思考题", TEAL, w=1.45, h=0.40)
    add_text(s, 0.95, 5.18, 11.6, 0.9,
             [{"text": "回想你最近一次改善：它断在了哪一环？是没做DOE验证，还是没固化成标准、没培训复制？",
               "size": 14.5, "bold": True, "color": NAVY, "line": 1.15}],
             anchor=MSO_ANCHOR.MIDDLE)
    footer_image(s, "七步横向流程箭头图；可在「标准固化」「培训复制」两步上加高亮强调。")
    set_notes(s,
              "强调闭环里最容易丢的是后三环：固化、复制、追踪。很多工程师改完就走，"
              "导致同样问题换条线又复发。",
              "七步横向流程箭头图；标准固化与培训复制两步用橙色高亮。")
    return s


# ================================================================ P22 总结
def summary_slide():
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, NAVY)
    add_rect(s, 0, 0, 0.45, 7.5, ORANGE)
    add_text(s, 1.0, 0.7, 11.5, 0.5,
             [{"text": "课程总结", "size": 14, "bold": True, "color": ORANGE}])
    add_text(s, 1.0, 1.25, 11.5, 0.8,
             [{"text": "精益生产对模切工程师的意义", "size": 30, "bold": True, "color": WHITE}])
    pairs = [("选对工艺", "按订单量算综合成本"),
             ("管好材料", "效期 / 批次 / 先进先出"),
             ("减少异常", "首件 + 巡检 + 防错"),
             ("稳定良率", "用CPK与趋势说话"),
             ("降低成本", "消除看不见的浪费"),
             ("缩短交期", "让产品顺畅流动")]
    cols = 3
    cw, ch = 3.55, 1.25
    gx, gy = 0.35, 0.30
    top0 = 2.45
    for i, (k, v) in enumerate(pairs):
        r, c = divmod(i, cols)
        l = 1.0 + c * (cw + gx)
        t = top0 + r * (ch + gy)
        add_rect(s, l, t, cw, ch, RGBColor(0x2A, 0x49, 0x70), rounded=True)
        add_rect(s, l, t, 0.10, ch, ORANGE)
        add_text(s, l + 0.28, t + 0.16, cw - 0.4, 0.5,
                 [{"text": k, "size": 18, "bold": True, "color": WHITE}])
        add_text(s, l + 0.28, t + 0.68, cw - 0.4, 0.5,
                 [{"text": v, "size": 12.5, "color": RGBColor(0xC7, 0xD3, 0xE0)}])
    add_rect(s, 1.0, 6.05, 11.2, 0.92, RGBColor(0x12, 0x28, 0x44), rounded=True)
    add_text(s, 1.0, 6.05, 11.2, 0.92,
             [{"text": "一句话：让每一张料，都变成客户愿意买单的好产品。  ——  下周，你会从哪个浪费开始动手？",
               "size": 15, "bold": True, "color": ORANGE, "align": PP_ALIGN.CENTER}],
             anchor=MSO_ANCHOR.MIDDLE)
    s.notes_slide.notes_text_frame.text = (
        "【讲师备注】\n收尾回扣开场目标：精益=赚钱能力。布置作业：每位工程师选定一个浪费，"
        "两周内提交一份A3改善提案。\n\n【配图建议】\n六个关键词图标墙 + 课程核心图回顾。")


# ================================================================ 构建全部页面
cover()  # P1

# P2 课程目标
content_slide(
    2, "课程定位 · 为什么学", "课程目标：工程师为什么要学精益",
    ("核心内容", NAVY, CORE_BG, [
        "精益不是「多做产品」，而是「用更少资源做对的产品」",
        "工程师的真正战场：成本、良率、交期、稳定性",
        "目标：做出客户愿意买单、且公司有利润的产品",
        "学完你能：识别浪费、选对工艺、把异常变标准"]),
    ("案例", ORANGE, CASE_BG,
     "同一张料：A工程师只追产量、压低单价，但报废居高不下；B工程师先稳住良率，"
     "单价略高却把综合成本做得更低。客户和老板，最终为「综合成本」买单。"),
    "你过去一年最得意的改善，省的是「工时/产量」，还是「综合成本」？两者冲突时你怎么选？",
    "成本/良率/交期/品质 四象限平衡图；中心放「客户愿意买单」。",
    "强调精益=企业的赚钱能力，不是贴在墙上的口号。让工程师把自己定位为「利润的设计者」。")

# P3 工程师眼中的精益
content_slide(
    3, "现场视角 · 范围", "模切工程师眼中的精益生产",
    ("核心内容", NAVY, CORE_BG, [
        "精益改善范围 = 你每天接触的一切",
        "材料(膜/胶/钢片) · 刀模 · 设备 · 工艺路线",
        "换型 · 良率 · 人工动作 · 异常停机 · 客户投诉",
        "凡是「花了成本却没给客户增值」的，都是改善对象"]),
    ("案例", ORANGE, CASE_BG,
     "一次换型2小时、首件返工3次、排废掉片返工——这些数字都不在BOM报价里，"
     "却天天悄悄吃掉利润。它们才是工程师真正要管的成本。"),
    "列出你产线上「看不见、但最烧钱」的3个环节，并估算它们一个月吃掉多少利润。",
    "模切车间流程全景照片 + 在各工位标注潜在改善点(换型、排废、检验等)。",
    "目的是让学员意识到：精益不在书里，就在他每天站的工位上。")

# P4 五大原则总览
overview_slide(
    4, "五大原则 · 总览", "精益生产五大原则总览",
    [("01", "价值", "由客户定义什么才值钱"),
     ("02", "价值流", "看清从料到货的全过程"),
     ("03", "流动", "让产品不停、不等地走"),
     ("04", "拉动", "按需求生产，不囤货"),
     ("05", "尽善尽美", "持续改善，没有终点")],
    cols=5,
    intro="五个原则环环相扣：先定义价值，再看清价值流，让其流动、由客户拉动，最终走向尽善尽美。",
    note="先给整体框架，后面5页逐条结合模切展开。提醒学员五原则是一个闭环顺序，不是并列清单。",
    image="五个圆形/箭头串联的环形流程图，体现「闭环递进」。")

# P5 价值
content_slide(
    5, "五大原则 · 原则一", "原则一：价值（Value）",
    ("核心内容", NAVY, CORE_BG, [
        "价值由客户定义，不是工程师自我感动",
        "客户为四件事付费：价格、品质、交期、服务",
        "工程师的价值 = 用最合适的工艺满足这四点"]),
    ("案例", ORANGE, CASE_BG,
     "同一产品可用圆刀/平刀/手动/高速冲压。1K片样单，平刀或手动最划算；"
     "100K大单，上圆刀或高速冲压单价才低。选错工艺：要么模具费打水漂，要么产能拖垮交期。"),
    "选择工艺路线时，应该优先看什么——订单数量？精度？交期？还是综合成本？",
    "「不同工艺 vs 订单量」的单件成本交叉曲线图，标出各工艺的成本拐点。",
    "引出核心观点：没有最好的工艺，只有最匹配这张订单的工艺。")

# P6 价值流
content_slide(
    6, "五大原则 · 原则二", "原则二：价值流（Value Stream）",
    ("核心内容", NAVY, CORE_BG, [
        "价值流 = 从材料进厂到成品出货的全链路",
        "把每个工序分成：增值 / 必要不增值 / 纯浪费",
        "工程师要会画流程图，找出停滞与浪费点"]),
    ("案例", ORANGE, CASE_BG,
     "保护膜复合→分切→模切→排废→检验→包装。真正改变形态、客户愿意付钱的是「模切成型」；"
     "搬运、等待、返工，客户一分钱都不会付。"),
    "你的产线里，哪些工序只是搬运、等待、返工？它们占了整个流程多少时间？",
    "价值流图(VSM)：增值工序用绿色、纯浪费用红色标注，并标出各段停留时间。",
    "引入「增值比(VA Ratio)」概念：增值时间/总周期时间，通常低得惊人。")

# P7 流动
content_slide(
    7, "五大原则 · 原则三", "原则三：流动（Flow）",
    ("核心内容", NAVY, CORE_BG, [
        "让产品连续顺畅地流，减少等待、堆积、中断",
        "流动越顺，在制品越少，问题暴露越快",
        "流动的三大敌人：异常停机、换型慢、批量过大"]),
    ("案例", ORANGE, CASE_BG,
     "圆刀连续生产效率很高，但一次跳废/接料异常若没被及时发现停机，"
     "可能连续报废几百米料。流速快是一把双刃剑——快，必须建立在稳的基础上。"),
    "稳定流动的前提是什么？设备稳定、来料稳定、标准化、还是防错与快速报警？",
    "连续卷料产线示意 + 异常自动报警/急停装置的标注。",
    "强调「快」与「稳」的辩证关系；连续高速产线尤其需要在线检测与急停。")

# P8 拉动
content_slide(
    8, "五大原则 · 原则四", "原则四：拉动（Pull）",
    ("核心内容", NAVY, CORE_BG, [
        "按客户/后工序的真实需求生产，不提前、不超量",
        "拉动可减少库存、减少呆滞、减少设变损失",
        "不是所有产品都能拉动，要先分类管理"]),
    ("案例", ORANGE, CASE_BG,
     "为了「省换型」，提前冲了一大批钢片半成品；结果客户改图、来料判退，"
     "半成品全部呆滞报废。省下的那点换型费，远远不够赔库存损失。"),
    "哪些产品适合备库存(通用、稳定)？哪些必须严格按单生产(易改版、高单价)？",
    "「推动式 vs 拉动式」生产对比图；配看板/超市库存示意。",
    "引入看板与安全库存分级思路：通用件可备、定制件必须按单。")

# P9 尽善尽美
content_slide(
    9, "五大原则 · 原则五", "原则五：尽善尽美（Perfection）",
    ("核心内容", NAVY, CORE_BG, [
        "持续改善，永远有下一个更好的版本",
        "把「救火」变成「标准」，把「个人经验」变成「组织能力」",
        "用数据说话：DOE、CPK、趋势追踪"]),
    ("案例", ORANGE, CASE_BG,
     "撕膜破损率偏高，通过DOE系统验证保护膜克重、胶系、剥离力的组合，"
     "锁定最优参数区间，破损率大幅下降，并把参数写进作业标准与首件检查表。"),
    "你如何把一次成功的异常处理，固化成下次不会再犯的标准？",
    "PDCA循环图 + DOE参数对比表(克重/胶系/剥离力 vs 破损率)。",
    "强调改善必须固化，否则人一走就回退。引出第20页的改善闭环。")

# P10 八大浪费总览
overview_slide(
    10, "八大浪费 · 总览", "八大浪费总览（TIM WOODS）",
    [("01", "过量生产", "做太多、做太早"),
     ("02", "等待", "人/机/料的空等"),
     ("03", "搬运", "反复转运不增值"),
     ("04", "过度加工", "做了客户不要的精度"),
     ("05", "库存", "压资金、会老化"),
     ("06", "动作", "多余的拿取翻转"),
     ("07", "缺陷", "返工与报废"),
     ("08", "人才浪费", "经验不沉淀、不被听见")],
    cols=4,
    intro="八大浪费用 TIM WOODS 记忆；其中「过量生产」是万恶之源，会衍生出库存、搬运、等待等其它浪费。",
    note="先建立八大浪费整体认知，后面8页逐条结合模切现场展开案例与改善动作。",
    image="TIM WOODS 八格图标墙，每格一个直观图标。")

# P11-P18 八大浪费 (案例 + 改善动作 + 思考题)
wastes = [
    (11, "浪费一", "过量生产（Overproduction）",
     "为凑产量、为「省换型」，提前生产大量钢片半成品；客户设计变更后全部呆滞报废。",
     ["小批量验证通过后再放量", "按需求/按订单生产，不提前冲货", "设定安全库存上限与呆滞预警线"],
     "你产线最近一次「做多了」造成的损失有多大？根因是计划排程，还是工程抢产量？",
     "仓库里堆积的呆滞钢片半成品照片 + 呆滞金额趋势条形图。",
     "过量生产是万恶之源，会连带产生库存、搬运、缺陷。重点是建立放量前的小批量验证关卡。"),
    (12, "浪费二", "等待（Waiting）",
     "机台等刀模、等材料、等工程确认首件、等品质判定，设备与人员空转，稼动率被拉低。",
     ["换型前备料/备模清单(SMED)", "工程首件确认机制并设定响应时限", "明确异常响应标准：谁负责、多久到场"],
     "你产线最长的「等待」发生在哪个环节？谁有权、有能力去消除它？",
     "设备停机原因柏拉图 + 稼动率(OEE)看板。",
     "把等待量化成停机时间和损失金额；引入SMED与首件确认时限，是见效最快的改善。"),
    (13, "浪费三", "搬运（Transportation）",
     "材料、半成品、治具在不同楼层/区域之间反复转运，既占用工时，又容易磕碰与混料。",
     ["按工艺顺序优化车间布局(就近原则)", "物料定置定位、目视化", "减少中转次数与上下楼搬运"],
     "画一张你某个产品的「搬运路线图」，数一数有几次搬运其实是多余的？",
     "意大利面图(Spaghetti Diagram)：用线条画出物料的实际移动轨迹。",
     "搬运100%不增值。用意面图让学员直观看到混乱路线，再讨论布局优化。"),
    (14, "浪费四", "过度加工（Over-processing）",
     "对客户根本不要求的尺寸做过度管控、全检、高标准，导致检验时间长、良率被人为压低。",
     ["识别关键尺寸(CTQ)与非关键尺寸", "非关键尺寸合理放宽", "公差与功能匹配，不为「保险」而过度"],
     "你的检验项里，有多少是「客户没要求、但我们一直在管」的项目？",
     "图纸上关键尺寸(红)与非关键尺寸(灰)的标注对比图。",
     "过度加工常被误当成「质量好」。要回到客户要求与功能本身，区分CTQ与一般尺寸。"),
    (15, "浪费五", "库存（Inventory）",
     "保护膜、双面胶、离型膜库存过多，批次老化后粘性/剥离力发生变化，一上线就异常。",
     ["材料有效期管理与到期预警", "严格执行先进先出(FIFO)", "关键材料按批次验证合格后再投产"],
     "你最近一次「材料放坏了」是哪种料？当时有没有有效期预警和批次追溯？",
     "FIFO货架 + 批次/效期色标标签 + 库龄分析图。",
     "胶类材料对库龄极敏感。强调库存不只压资金，还会因老化直接造成品质异常。"),
    (16, "浪费六", "动作（Motion）",
     "人工排废、拿取、翻转、贴标动作过多，效率低，且容易混料、贴错标。",
     ["设计治具替代手工动作", "用ECRS合并/减少空手与重复动作", "改善作业台布局与取放高度"],
     "你工位上重复次数最多的动作是哪个？能不能用一个治具就替代掉？",
     "改善前/后的作业动作对比图，标出被消除的多余动作。",
     "动作浪费藏在「看起来在忙」里。用ECRS(取消/合并/重排/简化)逐个动作审视。"),
    (17, "浪费七", "缺陷（Defects）",
     "压伤、溢胶、掉片、漏铜、尺寸偏移、排废不良——轻则返工，重则整批报废与客诉。",
     ["首件确认把关", "过程巡检(定频次 + SPC监控)", "刀模寿命管理 + 异常停机标准(发现即停)"],
     "你产线的Top3缺陷是什么？根因清楚吗？有没有对应的防错措施？",
     "缺陷柏拉图(找Top3) + 针对首要缺陷的鱼骨图。",
     "缺陷是最贵的浪费。强调发现即停，以及刀模寿命与缺陷率的强相关性。"),
    (18, "浪费八", "人才浪费（Non-utilized Talent）",
     "工程师天天救火、不沉淀标准；一线员工发现了异常，却没有反馈和被采纳的渠道，经验白白流失。",
     ["建立异常复盘机制", "经验标准化：SOP + 案例库", "现场改善提案制度并配激励"],
     "你团队最值钱的经验，是存在「某个老师傅脑子里」，还是写进了标准文件里？",
     "改善提案看板 / 工程案例知识库界面截图。",
     "人才浪费最隐蔽也最致命。让一线有发声渠道，让工程师的经验能被组织复用。"),
]
for page, kicker, title, case, improve, q, img, note in wastes:
    content_slide(
        page, "八大浪费 · " + kicker, title,
        ("案例", ORANGE, CASE_BG, case),
        ("改善动作", GREEN, IMPR_BG, improve),
        q, img, note)

# P19 矩阵
matrix_slide()

# P20 改善闭环
loop_slide()

# P21 课堂讨论
content_slide(
    21, "实战演练 · 分组讨论", "课堂讨论：从异常到改善",
    ("任选一个真实异常", NAVY, CORE_BG, [
        "保护膜撕膜破损   ·   钢片掉片   ·   尺寸CPK不达标",
        "排废不良   ·   漏铜",
        "（建议各组选一个你产线上正在发生的真问题）"]),
    ("分组按三步讨论", ORANGE, CASE_BG, [
        "① 浪费在哪里？(对照八大浪费逐条找)",
        "② 根因是什么？(5Why / 鱼骨，区分人机料法环)",
        "③ 工程师能做什么？(对策 + 如何固化成标准)"]),
    "讨论产出：每组输出一页A3改善提案——现状 → 目标 → 原因 → 对策 → 标准化，限时5分钟汇报。",
    "A3改善报告模板；旁边放五大原则与八大浪费速查卡供讨论参照。",
    "控制节奏：分组10分钟讨论、每组5分钟汇报。引导学员把讨论收敛到「可固化的标准」上。")

# P22 总结
summary_slide()

prs.save("模切行业精益生产工程培训课程.pptx")
print("OK slides =", len(prs.slides._sldIdLst))
