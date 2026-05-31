# -*- coding: utf-8 -*-
"""
《模切行业新能源领域 2026 年新材料发展方向》PPT 生成脚本
从模切材料工程师 + 工艺开发 + 企业发展角度，分析 2026 年值得重点布局的
新能源新材料、新工艺与新应用场景。
依赖: python-pptx
运行: python3 generate_new_energy_ppt.py
输出: 模切行业新能源领域2026新材料发展方向.pptx
"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---------------------------------------------------------------- 主题配色
NAVY   = RGBColor(0x10, 0x2A, 0x43)   # 主色 深蓝
TEAL   = RGBColor(0x0E, 0x7C, 0x86)   # 辅色 青
GREEN  = RGBColor(0x1F, 0x9D, 0x55)   # 新能源 绿
ORANGE = RGBColor(0xE8, 0x6A, 0x2A)   # 强调 橙
RED    = RGBColor(0xC0, 0x39, 0x2B)   # 风险 红
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
DARK   = RGBColor(0x24, 0x2E, 0x39)   # 正文深灰
GRAY   = RGBColor(0x55, 0x61, 0x70)   # 次要灰

CORE_BG = RGBColor(0xEA, 0xF2, 0xF8)  # 核心观点底
MAT_BG  = RGBColor(0xEF, 0xF4, 0xF9)  # 关键材料底
SCN_BG  = RGBColor(0xE7, 0xF3, 0xF2)  # 应用场景底
OPP_BG  = RGBColor(0xEA, 0xF5, 0xEE)  # 模切机会底
DIF_BG  = RGBColor(0xFD, 0xF1, 0xE8)  # 加工难点底
ADV_BG  = RGBColor(0xE9, 0xF1, 0xFA)  # 工程师建议底
CARD_BG = RGBColor(0xF5, 0xF8, 0xFB)  # 通用卡片底
Q_BG    = RGBColor(0xE7, 0xF0, 0xF2)  # 思考题底

FONT = "微软雅黑"
TOTAL = 21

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
    add_rect(slide, 0, 1.08, 13.333, 0.07, GREEN)
    if kicker:
        add_text(slide, 0.55, 0.13, 9.0, 0.30,
                 [{"text": kicker, "size": 11.5, "bold": True, "color": RGBColor(0x6F, 0xD8, 0x9B)}])
    add_text(slide, 0.55, 0.40, 10.5, 0.62,
             [{"text": title, "size": 23, "bold": True, "color": WHITE}],
             anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, 11.0, 0.0, 2.0, 1.08,
             [{"text": "%02d / %d" % (page, TOTAL), "size": 13, "bold": True,
               "color": RGBColor(0xB9, 0xC6, 0xD4), "align": PP_ALIGN.RIGHT}],
             anchor=MSO_ANCHOR.MIDDLE)


def footer_note(slide, text):
    add_text(slide, 0.55, 6.95, 12.2, 0.40,
             [{"text": text, "size": 10.5, "bold": False, "color": GRAY}],
             anchor=MSO_ANCHOR.MIDDLE)


def set_notes(slide, note):
    tf = slide.notes_slide.notes_text_frame
    tf.text = "【讲师/汇报备注】\n" + note


# ---------------------------------------------------------------- 卡片块
def block(slide, l, t, w, h, label, accent, fill, content, label_w=1.45,
          body_size=12.5, anchor=MSO_ANCHOR.TOP):
    add_rect(slide, l, t, w, h, fill, rounded=True)
    add_rect(slide, l, t + 0.10, 0.09, h - 0.20, accent)
    add_pill(slide, l + 0.20, t - 0.18, label, accent, w=label_w, h=0.38, size=12.5)
    paras = []
    if isinstance(content, str):
        paras.append({"text": content, "size": body_size, "color": DARK, "line": 1.16})
    else:
        for it in content:
            paras.append({"text": it, "size": body_size, "color": DARK,
                          "bullet": True, "space_after": 3, "line": 1.04})
    add_text(slide, l + 0.30, t + 0.26, w - 0.48, h - 0.36, paras,
             anchor=anchor if isinstance(content, str) else MSO_ANCHOR.TOP)


# ================================================================ P1 封面
def cover():
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, NAVY)
    add_rect(s, 0, 0, 0.45, 7.5, GREEN)
    add_rect(s, 0, 5.05, 13.333, 0.06, ORANGE)
    add_text(s, 1.0, 0.78, 11.5, 0.5,
             [{"text": "NEW ENERGY · DIE-CUTTING MATERIALS · 2026", "size": 13, "bold": True,
               "color": RGBColor(0x6F, 0xD8, 0x9B)}])
    add_text(s, 1.0, 1.75, 11.5, 2.1,
             [{"text": "模切行业新能源领域", "size": 44, "bold": True, "color": WHITE,
               "space_after": 6},
              {"text": "2026 年新材料发展方向", "size": 44, "bold": True, "color": WHITE}],
             anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, 1.0, 4.05, 11.5, 0.8,
             [{"text": "机会 · 风险 · 行动 —— 从加工厂走向材料方案商", "size": 21, "bold": False,
               "color": RGBColor(0xC7, 0xD3, 0xE0)}])
    add_text(s, 1.0, 5.40, 11.7, 1.5,
             [{"text": "汇报对象：新能源客户 ｜ 模切工艺工程师 ｜ 材料开发工程师 ｜ 项目经理 ｜ 中高层管理",
               "size": 14.5, "bold": False, "color": WHITE, "space_after": 8},
              {"text": "覆盖：动力 / 储能电池 · 三电系统 · CCS/FPC/FDC/Busbar · 绝缘/导热/缓冲/防火/密封/胶粘/复合集成",
               "size": 13.5, "bold": True, "color": RGBColor(0x6F, 0xD8, 0x9B)}])
    set_notes(s, "开场1分钟：本报告不做材料科普，而是从模切加工与企业发展角度，"
                 "判断2026年哪些新能源新材料值得提前投入工艺与样品储备。结论在最后两页。")


# ================================================================ 概览卡片页
def overview_slide(page, kicker, title, items, cols, intro, note):
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, page, kicker, title)
    if intro:
        add_text(s, 0.55, 1.28, 12.2, 0.5,
                 [{"text": intro, "size": 14, "bold": True, "color": GRAY, "line": 1.1}])
    n = len(items)
    rows = (n + cols - 1) // cols
    top0 = 2.02 if intro else 1.55
    gap_x, gap_y = 0.26, 0.26
    card_w = (12.23 - gap_x * (cols - 1)) / cols
    avail_h = 6.55 - top0
    card_h = (avail_h - gap_y * (rows - 1)) / rows
    palette = [NAVY, TEAL, GREEN, ORANGE]
    for idx, (num, name, desc) in enumerate(items):
        r, c = divmod(idx, cols)
        l = 0.55 + c * (card_w + gap_x)
        t = top0 + r * (card_h + gap_y)
        accent = palette[idx % len(palette)]
        add_rect(s, l, t, card_w, card_h, CARD_BG, rounded=True, line=RGBColor(0xDD, 0xE4, 0xEC))
        add_rect(s, l, t, card_w, 0.12, accent)
        add_text(s, l + 0.18, t + 0.16, card_w - 0.36, 0.5,
                 [{"text": num, "size": 22, "bold": True, "color": accent}])
        add_text(s, l + 0.18, t + 0.64, card_w - 0.36, 0.5,
                 [{"text": name, "size": 15, "bold": True, "color": NAVY}])
        add_text(s, l + 0.18, t + 1.12, card_w - 0.36, card_h - 1.2,
                 [{"text": desc, "size": 11.5, "color": DARK, "line": 1.12}])
    footer_note(s, "图示为框架概览，后续逐项展开机会 / 难点 / 工程师建议。")
    set_notes(s, note)
    return s


# ================================================================ 材料方向页
def material_slide(page, idx_label, title, core, materials, scenes, opps, diffs, advice, note):
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, page, "新材料方向 · " + idx_label, title)
    # 核心观点 banner
    add_rect(s, 0.55, 1.42, 12.23, 0.80, CORE_BG, rounded=True)
    add_rect(s, 0.55, 1.52, 0.09, 0.60, ORANGE)
    add_pill(s, 0.74, 1.24, "核心观点", ORANGE, w=1.45, h=0.38, size=12.5)
    add_text(s, 2.30, 1.46, 10.35, 0.72,
             [{"text": core, "size": 13.5, "bold": True, "color": NAVY, "line": 1.12}],
             anchor=MSO_ANCHOR.MIDDLE)
    # 2x2 网格
    gx = 0.28
    cw = (12.23 - gx) / 2
    top1 = 2.50
    rh = 1.55
    top2 = top1 + rh + 0.22
    block(s, 0.55, top1, cw, rh, "关键材料", NAVY, MAT_BG, materials, body_size=11.5)
    block(s, 0.55 + cw + gx, top1, cw, rh, "应用场景", TEAL, SCN_BG, scenes, body_size=11.5)
    block(s, 0.55, top2, cw, rh, "模切机会", GREEN, OPP_BG, opps, body_size=11.5)
    block(s, 0.55 + cw + gx, top2, cw, rh, "加工难点", ORANGE, DIF_BG, diffs, body_size=11.5)
    # 工程师建议 bar
    by = top2 + rh + 0.22
    add_rect(s, 0.55, by, 12.23, 0.80, ADV_BG, rounded=True)
    add_rect(s, 0.55, by + 0.10, 0.09, 0.60, NAVY)
    add_pill(s, 0.74, by - 0.18, "工程师建议", NAVY, w=1.62, h=0.38, size=12.5)
    add_text(s, 2.46, by + 0.04, 10.2, 0.72,
             [{"text": advice, "size": 13, "bold": True, "color": NAVY, "line": 1.12}],
             anchor=MSO_ANCHOR.MIDDLE)
    set_notes(s, note)
    return s


# ================================================================ 通用表格
def make_table(s, headers, data, top, height, col0w, head_size=9, body_size=8.5,
               highlight_col=None):
    rows = len(data) + 1
    cols = len(headers)
    left = Inches(0.4)
    width = Inches(12.53)
    tbl = s.shapes.add_table(rows, cols, left, Inches(top), width, Inches(height)).table
    first = Inches(col0w)
    rest = int((Inches(12.53) - first) / (cols - 1))
    tbl.columns[0].width = first
    for c in range(1, cols):
        tbl.columns[c].width = rest
    head_h = 0.46
    tbl.rows[0].height = Inches(head_h)
    rh = (height - head_h) / (rows - 1)
    for r in range(1, rows):
        tbl.rows[r].height = Inches(rh)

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
        cell = tbl.cell(0, c)
        fill_cell(cell, NAVY)
        cell_text(cell, h, head_size, True, WHITE)
    for r, row in enumerate(data, start=1):
        band = RGBColor(0xF1, 0xF5, 0xF9) if r % 2 else WHITE
        for c, val in enumerate(row):
            cell = tbl.cell(r, c)
            if c == 0:
                fill_cell(cell, RGBColor(0xE3, 0xEA, 0xF2))
                cell_text(cell, val, body_size + 0.5, True, NAVY, align=PP_ALIGN.LEFT)
            elif highlight_col is not None and c == highlight_col:
                fill_cell(cell, RGBColor(0xEA, 0xF5, 0xEE))
                cell_text(cell, val, body_size, True, GREEN)
            else:
                fill_cell(cell, band)
                cell_text(cell, val, body_size, False, DARK)
    return tbl


def priority_matrix_slide(page):
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, page, "决策工具 · 表一", "新能源模切新材料开发优先级矩阵")
    headers = ["材料方向", "应用场景", "市场增长", "技术壁垒", "加工难度",
               "验证周期", "毛利空间", "优先级", "公司应准备的能力"]
    data = [
        ["高耐压绝缘", "电芯/模组/CCS", "高", "中", "中", "2-4月", "中", "★★★★", "薄型精密冲切·耐压验证"],
        ["阻燃防火(气凝胶)", "电芯隔热/Pack防火", "高", "高", "高", "4-6月", "高", "★★★★★", "气凝胶复合封边·防粉尘"],
        ["导热散热", "模组/电控/水冷板", "高", "中高", "中高", "3-5月", "中高", "★★★★★", "软料低损伤·自动贴装"],
        ["缓冲减震", "电芯膨胀/模组", "高", "中", "中高", "2-4月", "中", "★★★★", "厚料回弹补偿·阻燃料"],
        ["密封防水", "Pack/储能柜/桩", "中高", "中", "中", "3-5月", "中", "★★★", "框型整排废·自动贴装"],
        ["胶粘复合", "全品类背胶/转贴", "高", "中", "中", "2-3月", "中", "★★★★", "胶系-离型匹配·UV减粘"],
        ["箔+PI/PET复合", "FDC/软连接/屏蔽", "高", "高", "高", "4-6月", "高", "★★★★★", "多层套位·激光复合"],
        ["CCS/FDC/Busbar", "模组采样/母排", "高", "高", "高", "4-6月", "高", "★★★★★", "组件级复合方案"],
        ["储能新材料", "大电芯/储能柜", "高", "中", "中高", "3-5月", "中", "★★★★", "大幅宽·自动排废降本"],
        ["固态/钠电/复合铜箔", "前瞻·中试", "远期高", "高", "高", "6月+", "待定", "★★ 卡位", "超薄复合预研·联合开发"],
    ]
    make_table(s, headers, data, top=1.40, height=5.05, col0w=1.55,
               head_size=9, body_size=8.6, highlight_col=7)
    add_text(s, 0.4, 6.55, 12.5, 0.7,
             [{"text": "读表口诀：★★★★★ = 高增长 + 高壁垒 + 高毛利，优先投研发与样品；"
                       "★★★ 多为成熟件，靠工艺与成本取胜；卡位项以联合开发占位，不急于上产线。",
               "size": 11, "bold": True, "color": TEAL, "line": 1.12}])
    set_notes(s, "本表是全篇决策核心。建议按『增长×壁垒×毛利』三高交集筛重点，"
                 "再用『加工难度×验证周期』评估投入资源与回报节奏。")
    return s


def material_list_slide(page):
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, page, "决策工具 · 表二", "2026 年模切企业重点开发材料清单")
    headers = ["材料名称", "对应新能源应用", "推荐厚度/结构", "关键性能指标",
               "典型加工方式", "常见失效问题", "验证项目", "开发等级"]
    data = [
        ["薄型PET绝缘膜", "电芯/模组绝缘", "0.05-0.25mm", "耐压·CTI·UL94", "圆刀/平刀", "毛边·翘曲", "耐压·老化", "A"],
        ["PI膜(背胶)", "CCS/高温绝缘", "0.025-0.1mm", "耐温·耐压·尺寸稳定", "平刀/激光", "分层·回弹", "高温·耐压", "A"],
        ["气凝胶复合片", "电芯隔热/防火", "1-5mm+蒙皮", "导热≤0.02·耐火", "平刀复合封边", "掉粉·脆裂", "防火·掉粉", "A+"],
        ["云母片", "模组防火隔板", "0.15-0.5mm", "耐温·绝缘强度", "平刀/激光", "掉粉·脆裂", "耐温·耐压", "A"],
        ["导热硅胶片", "模组/电控散热", "0.5-3mm", "导热1-6W·低硬度", "平刀/自动立切", "粘刀·压伤", "导热·压缩", "A+"],
        ["PU/PORON泡棉", "缓冲/密封填充", "0.3-3mm", "低CS·回弹·阻燃", "平刀/立切", "回弹·分层", "压缩永久变形", "A"],
        ["硅胶泡棉", "密封/防火缓冲", "0.5-3mm", "耐候·阻燃·回弹", "平刀", "排废·错位", "耐候·压缩", "B+"],
        ["丙烯酸泡棉胶/VHB", "Pack结构密封", "0.5-2mm", "粘接·耐候·密封", "平刀/转贴", "翘边·残胶", "持粘·密封", "B+"],
        ["导热双面胶", "散热件固定", "0.1-0.5mm", "导热·粘接力", "圆刀/转贴", "溢胶·失粘", "导热·持粘", "B+"],
        ["铜箔+PI+胶复合", "FDC/软连接", "多层复合", "载流·结合力·耐压", "多层套位/激光", "漏铜·错位", "结合力·载流", "A+"],
        ["复合铜箔(PET镀铜)", "复合集流体(前瞻)", "4.5-8μm基膜", "导电·抗拉·无褶皱", "超薄分切/模切", "褶皱·镀层损伤", "导电·良率", "C 卡位"],
    ]
    make_table(s, headers, data, top=1.40, height=5.10, col0w=1.85,
               head_size=9, body_size=8.4, highlight_col=7)
    add_text(s, 0.4, 6.58, 12.5, 0.6,
             [{"text": "开发等级：A+ 立即立项并配专人 / 联合客户；A 半年内建工艺包与样品库；"
                       "B+ 跟随订单开发；C 预研卡位、暂不投产线。",
               "size": 11, "bold": True, "color": TEAL, "line": 1.12}])
    set_notes(s, "本表落到具体料号，可直接转成材料开发立项清单。"
                 "厚度/性能为典型区间，需结合客户实际规格细化。")
    return s


# ================================================================ 通用三区内容页
def content_slide(page, kicker, title, blockA, blockB, question, note):
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, page, kicker, title)
    block(s, 0.55, 1.50, 12.23, 1.92, *blockA, body_size=13)
    block(s, 0.55, 3.62, 12.23, 1.92, *blockB, body_size=13)
    add_rect(s, 0.55, 5.74, 12.23, 1.08, Q_BG, rounded=True)
    add_rect(s, 0.55, 5.84, 0.09, 0.88, TEAL)
    add_pill(s, 0.74, 5.56, "关键判断", TEAL, w=1.55, h=0.38, size=12.5)
    add_text(s, 2.40, 5.78, 10.2, 1.0,
             [{"text": question, "size": 13.5, "bold": True, "color": NAVY, "line": 1.14}],
             anchor=MSO_ANCHOR.MIDDLE)
    set_notes(s, note)
    return s


# ================================================================ 结论 Top5 页
def conclusion_slide(page):
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, page, "最终结论 · 重点布局", "2026 年最值得布局的 5 个方向")
    items = [
        ("1", "气凝胶复合防火隔热", "安全法规强制上量，技术壁垒高、毛利好；先解决掉粉与复合封边，就拿到护城河。", GREEN),
        ("2", "高导热 / 低应力导热材料", "快充与高功率刚需，量价齐升；攻克软料低损伤模切 + 自动贴装即可规模放量。", TEAL),
        ("3", "CCS / FDC / Busbar 复合集成件", "集成母排替代线束是确定趋势，是模切『方案商化』最佳切入口，单值与黏性最高。", NAVY),
        ("4", "箔 + PI/PET 多层复合集成", "FDC/软连接核心载体，多层套位+激光复合壁垒高，做成即长期高毛利订单。", ORANGE),
        ("5", "高耐压薄型绝缘(国产替代)", "最稳基本盘，800V 拉动高耐压+薄型化，叠加进口 PI/NOMEX 国产替代红利。", TEAL),
    ]
    top0 = 1.42
    ch = 1.00
    gap = 0.12
    for i, (rank, name, why, accent) in enumerate(items):
        t = top0 + i * (ch + gap)
        add_rect(s, 0.55, t, 12.23, ch, CARD_BG, rounded=True, line=RGBColor(0xDD, 0xE4, 0xEC))
        add_rect(s, 0.55, t, 0.10, ch, accent)
        circ = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.80), Inches(t + 0.24),
                                  Inches(0.52), Inches(0.52))
        circ.fill.solid(); circ.fill.fore_color.rgb = accent
        circ.line.fill.background(); no_shadow(circ)
        cp = circ.text_frame.paragraphs[0]; cp.alignment = PP_ALIGN.CENTER
        cr = cp.add_run(); cr.text = rank; style_run(cr, 20, True, WHITE)
        add_text(s, 1.55, t + 0.10, 3.55, ch - 0.2,
                 [{"text": name, "size": 15.5, "bold": True, "color": NAVY}],
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(s, 5.20, t + 0.08, 7.45, ch - 0.16,
                 [{"text": why, "size": 12, "color": DARK, "line": 1.12}],
                 anchor=MSO_ANCHOR.MIDDLE)
    set_notes(s, "5个方向的共同逻辑：高壁垒 + 高毛利 + 可工艺化。前4个是进攻(拉开差距)，"
                 "第5个是防守与现金流(守住基本盘并吃国产替代)。")
    return s


# ================================================================ 总结页
def summary_slide(page):
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, NAVY)
    add_rect(s, 0, 0, 0.45, 7.5, GREEN)
    add_text(s, 1.0, 0.66, 11.5, 0.5,
             [{"text": "总结", "size": 14, "bold": True, "color": RGBColor(0x6F, 0xD8, 0x9B)}])
    add_text(s, 1.0, 1.18, 11.5, 0.9,
             [{"text": "从加工厂走向材料方案商", "size": 30, "bold": True, "color": WHITE}])
    pairs = [("懂材料", "建材料 + 失效数据库"),
             ("懂工艺", "复合 / 精密 / 自动化能力"),
             ("懂场景", "对齐电芯/Pack/电控需求"),
             ("做方案", "从单件到组件级供货"),
             ("控风险", "小批量验证 + 批次追溯"),
             ("拿毛利", "押高壁垒高增长方向")]
    cols = 3
    cw, ch = 3.55, 1.22
    gx, gy = 0.35, 0.30
    top0 = 2.40
    for i, (k, v) in enumerate(pairs):
        r, c = divmod(i, cols)
        l = 1.0 + c * (cw + gx)
        t = top0 + r * (ch + gy)
        add_rect(s, l, t, cw, ch, RGBColor(0x1B, 0x3A, 0x57), rounded=True)
        add_rect(s, l, t, 0.10, ch, GREEN)
        add_text(s, l + 0.28, t + 0.14, cw - 0.4, 0.5,
                 [{"text": k, "size": 18, "bold": True, "color": WHITE}])
        add_text(s, l + 0.28, t + 0.66, cw - 0.4, 0.5,
                 [{"text": v, "size": 12, "color": RGBColor(0xC7, 0xD3, 0xE0)}])
    add_rect(s, 1.0, 6.02, 11.2, 0.92, RGBColor(0x0B, 0x20, 0x36), rounded=True)
    add_text(s, 1.0, 6.02, 11.2, 0.92,
             [{"text": "一句话：谁先把『材料 + 工艺 + 验证』做成方案，谁就从比价格的乙方，变成被指定的合作方。",
               "size": 14.5, "bold": True, "color": RGBColor(0x6F, 0xD8, 0x9B), "align": PP_ALIGN.CENTER}],
             anchor=MSO_ANCHOR.MIDDLE)
    set_notes(s, "收尾回扣主题：2026的竞争不在『谁切得便宜』，而在『谁能提供经过验证的材料方案』。")
    return s


# ================================================================ 行动计划 / 结尾页
def action_slide(page):
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, page, "讨论 · 行动计划", "讨论与下一步行动")
    block(s, 0.55, 1.50, 12.23, 2.05,
          "三个月行动项", GREEN, OPP_BG,
          ["立项 A+ 方向：气凝胶复合、导热硅胶片、箔+PI 复合，各配专人 + 样品计划",
           "搭建材料数据库 v1：先录入现有在用料的性能 / 工艺 / 失效记录",
           "选 1 家标杆客户共建 CCS / FDC 组件级方案，争取联合开发"],
          body_size=12.5)
    block(s, 0.55, 3.78, 12.23, 2.05,
          "现场讨论题", ORANGE, DIF_BG,
          ["我们目前订单中，『客户给图给料』与『我们给方案』各占多少？",
           "哪一个高壁垒方向，我们已具备 60% 工艺能力、可以最快突破？",
           "若客户明年要 800V / 大电芯 / CCS 集成件，我们今天缺哪块能力？"],
          body_size=12.5)
    add_rect(s, 0.55, 6.05, 12.23, 0.80, RGBColor(0x0B, 0x20, 0x36), rounded=True)
    add_text(s, 0.55, 6.05, 12.23, 0.80,
             [{"text": "下一步：每个重点方向输出一页 A4 立项卡 —— 材料 → 客户 → 工艺缺口 → 验证项 → 时间表。",
               "size": 13.5, "bold": True, "color": RGBColor(0x6F, 0xD8, 0x9B), "align": PP_ALIGN.CENTER}],
             anchor=MSO_ANCHOR.MIDDLE)
    set_notes(s, "把会议收敛到可执行的立项卡上，避免『讨论很热闹、落地没动作』。"
                 "建议两周内提交各方向立项卡。")
    return s


# ================================================================ 构建全部页面
cover()  # P1

# P2 新能源行业对模切材料的新要求
overview_slide(
    2, "趋势驱动 · 新要求", "新能源行业对模切材料的新要求",
    [("01", "高安全", "热失控防护成红线，阻燃 / 防火 / 隔热件强制上量"),
     ("02", "高电压", "800V 快充平台普及，绝缘转向高耐压 + 薄型化"),
     ("03", "高散热", "大功率快充发热剧增，导热材料量价齐升"),
     ("04", "高集成", "CCS / FDC 集成母排替代线束，复合件成主流"),
     ("05", "高可靠", "IP67/68 防水、耐候、耐电解液、耐高低温"),
     ("06", "高自动化", "卷对卷 + 自动贴装，来料结构化、标准化")],
    cols=3,
    intro="新能源把模切件从『辅料』推向『功能件 / 安全件』——六个『高』，决定了 2026 的材料与工艺方向。",
    note="先建立大框架：客户需求升级 = 模切材料升级。每个『高』后面都对应一个材料方向与一个工艺能力缺口。")

# P3 2026 年新能源材料发展的核心逻辑
content_slide(
    3, "底层逻辑 · 为什么增长", "2026 年新能源材料发展的核心逻辑",
    ("三条增长主线", NAVY, CORE_BG, [
        "安全强制(法规升级)：防火 / 隔热 / 绝缘件刚性增长，不可省",
        "性能升级(快充 / 高压 / 大电芯)：导热 / 缓冲 / 绝缘量价齐升",
        "集成降本(CCS / 复合一体)：从单一材料加工走向多功能复合集成",
        "国产替代：进口 PI / 气凝胶 / 高端胶系的替代窗口已打开"]),
    ("对模切企业意味着什么", ORANGE, DIF_BG,
     "竞争焦点从『单价 + 良率』转向『材料方案 + 工艺壁垒』。谁先建起材料数据库、"
     "复合工艺与验证能力，谁就能从『按图加工的乙方』升级为『被客户指定的方案合作方』，"
     "拿到高毛利、长周期、强黏性的订单。"),
    "你公司当前订单约 80% 是『客户给图给料』还是『你给方案』？2026 想把比例推向哪边？",
    "强调：增长不是普涨，而是结构性机会——安全件最确定、复合集成件最高值、国产替代最稳。")

# P4-P13 十大材料方向
material_slide(
    4, "方向一", "高耐压绝缘材料",
    "800V 高压平台普及，绝缘从『够用』转向高耐压 + 薄型化 + 阻燃化，是模切最稳的基本盘，国产替代窗口已开。",
    ["PET / PI / PC / PP、FR4", "青稞纸 / NOMEX / 云母片", "陶瓷化硅胶、阻燃绝缘膜"],
    ["电芯蓝膜、端板与模组隔板绝缘", "电池包上盖、高压连接区", "CCS / Busbar 采样线路绝缘"],
    ["薄型 PET/PI(≤0.1mm)精密冲切", "复合绝缘(PET+PP / PI+胶)一体", "进口 PI / NOMEX 国产替代"],
    ["薄料毛边 / 分层、尺寸稳定性差", "PI 回弹翘曲、粉尘", "套位精度、排废易带料"],
    "优先建立薄型 PET/PI 精密模切工艺包，做 CTI / 耐压验证；适合批量化，建议提前打样卡位国产替代。",
    "基本盘但不简单：薄型化 + 高耐压是门槛。国产阻燃绝缘膜是这两年最现实的替代红利。")

material_slide(
    5, "方向二", "阻燃防火 / 隔热材料",
    "热失控防护是动力 / 储能安全红线，标准升级直接拉动防火隔热模切件；气凝胶复合是最大增量，壁垒高、毛利好。",
    ["云母片、气凝胶毡 / 复合片", "陶瓷纤维、玻纤布", "阻燃泡棉、防火硅胶片、陶瓷化硅胶"],
    ["电芯间隔热垫、模组防火隔板", "电池包上盖防火", "Pack 泄压 / 防喷火通道"],
    ["气凝胶 + 蒙皮(玻纤/PET/PI)复合冲切", "云母异形件、陶瓷化硅胶片", "高壁垒高毛利，方案级机会"],
    ["气凝胶掉粉 / 脆裂", "复合起泡分层、厚度不均", "刀具磨损快、粉尘环保压力"],
    "重点投入气凝胶复合封边工艺(防掉粉),建粉尘防护与刀具寿命数据；高壁垒方向,建议作为主攻重点。",
    "判断：气凝胶复合件会成为模切企业最重要的新机会之一——谁先解决掉粉与封边，谁就建立壁垒。")

material_slide(
    6, "方向三", "导热 / 散热材料",
    "高功率与快充使热管理需求陡增；导热材料从导热垫向高导热、低压缩应力、可返修演进,是量价齐升方向。",
    ["导热硅胶片、导热凝胶", "导热双面胶、石墨片", "导热泡棉、相变材料(PCM)"],
    ["电芯 / 模组与水冷板之间", "电池包底部导热", "OBC / DC-DC / 逆变器、IGBT、车载电子"],
    ["高导热软片精密冲切", "石墨片 + 保护膜复合、双面胶转贴", "自动贴装来料(适合自动贴合)"],
    ["材料软、粘刀、变形", "溢胶、厚度公差大", "低应力片易压伤、离型匹配难"],
    "攻克软质导热片低损伤模切 + 自动取放;建厚度公差与压缩应力档案;可批量,列为重点开发方向。",
    "快充越普及,导热件用量越大。难点不在切,而在『切完不变形、能自动贴装』。")

material_slide(
    7, "方向四", "缓冲减震材料",
    "电芯膨胀(尤其大电芯 / 储能)使缓冲从『填空』变『结构件』;低压缩永久变形 + 高回弹 + 阻燃是核心指标。",
    ["PU 泡棉、PORON、EVA", "硅胶泡棉、EPDM、CR、IXPE", "气凝胶复合缓冲材料"],
    ["电芯膨胀缓冲垫、端板缓冲", "模组间隙填充", "Pack 结构保护"],
    ["厚泡棉精密模切", "泡棉 + 胶 + 离型多层复合", "缓冲 + 阻燃一体件(平刀 / 自动立切)"],
    ["厚料分层、尺寸回弹难控", "胶层错位、排废困难", "压缩后尺寸漂移"],
    "建立厚泡棉回弹补偿数据库,主攻低 CS 永久变形料;可批量,适合提前打样储备应对大电芯放量。",
    "大电芯让缓冲件变厚变大,回弹与永久变形控制是核心 Know-how,值得沉淀成数据库。")

material_slide(
    8, "方向五", "密封 / 防水材料",
    "Pack IP67/IP68 成标配,储能柜 / 充电桩户外密封需求扩张;耐候 + 耐电解液 + 高压缩回弹是趋势。",
    ["硅胶泡棉、EPDM、PU 泡棉", "丙烯酸泡棉胶、VHB 胶", "发泡胶、液态密封(FIPG)"],
    ["Pack 上盖与进出线密封", "连接器密封、储能柜门", "充电桩外壳、车载电子防水"],
    ["密封泡棉异形框、VHB / 泡棉胶复合", "离型纸自动取放来料", "整框一体件(平刀 / 圆刀)"],
    ["厚胶排废、尺寸稳定", "离型纸匹配、自动取放粘连", "长边框接缝处理"],
    "攻框型件整框排废 + 自动贴装;建压缩回弹 / 耐候 / 耐电解液验证;可批量,列为重点开发。",
    "密封件看似传统,但户外储能 / 充电桩对耐候耐候性要求高,框型件的整排废与自动化是差异点。")

material_slide(
    9, "方向六", "胶粘 / 胶带复合材料",
    "新能源胶粘转向耐高温、阻燃、耐电解液、低 VOC / 低析出;模切机会在胶带复合、转贴与自动撕膜。",
    ["亚克力胶、硅胶胶、导热胶", "阻燃胶、低 VOC 胶", "可移除胶、UV 减粘胶、结构胶"],
    ["各类模切件背胶", "模组固定、FPC / CCS 贴附", "绝缘 / 导热 / 缓冲件载体胶"],
    ["胶带复合、双面胶转贴", "UV 减粘自动撕膜", "低析出胶国产替代(圆刀 + 复合)"],
    ["溢胶、残胶、翘边", "低温失粘、老化失效", "离型力不匹配"],
    "建胶系-离型-剥离力匹配数据库,推 UV 减粘自动化撕膜;可批量,是各方向的配套必备能力。",
    "胶是所有复合件的『隐性核心』。胶系与离型匹配做不好,再好的功能层也会失效。")

material_slide(
    10, "方向七", "铜箔 / 铝箔 / PI / PET 复合集成材料",
    "模切正从单一材料走向多功能复合集成;金属箔 + PI/PET + 胶是 FDC / 软连接核心载体,壁垒高、毛利好。",
    ["铜箔 / 铝箔 + PI/PET + 胶", "压延铜箔、FCCL", "屏蔽 / 导电复合膜"],
    ["FDC 软排、CCS 采样", "Busbar 绝缘包覆", "软连接、屏蔽接地"],
    ["多层异步复合、套位冲切", "钢片 / 铜箔 / PI 复合冲切", "激光 + 机械混合工艺(方案级)"],
    ["多层套位精度、金属毛刺 / 漏铜", "层间错位、复合气泡", "混合工艺协同难"],
    "主攻多层套位 + 激光复合工艺,建层间结合力与漏铜检测;壁垒高,建议作为重点投入方向。",
    "这是『复合集成』的硬骨头,也是护城河。多层套位与漏铜检测是核心能力门槛。")

material_slide(
    11, "方向八", "CCS / FDC / Busbar 相关模切材料",
    "CCS 集成母排取代线束是确定趋势,带动绝缘 + 导热 + 缓冲 + 胶的复合模切件,是『方案商化』最佳切入口。",
    ["PC / PET 绝缘片、阻燃绝缘膜", "FPC / FDC、铜铝 Busbar", "导热垫、缓冲泡棉"],
    ["CCS 集成支架绝缘", "FPC 采样、信号采集区", "Busbar 绝缘包覆与隔热"],
    ["绝缘+导热+缓冲多功能复合件", "整套配套供货(组件级)", "从单件走向组件方案"],
    ["多材料复合套位", "薄绝缘耐压、异形排废", "与下游 FPC / 注塑配合公差"],
    "围绕 CCS 做『组件级』材料方案,联合客户定义公差;高价值高黏性,列为重点战略布局。",
    "CCS 是模切从『卖片』到『卖组件方案』的最佳跳板,单值高、替换成本高、客户黏性强。")

material_slide(
    12, "方向九", "储能电池带来的新材料机会",
    "储能大电芯(314Ah+)与长时储能放量,安全与循环要求高,缓冲 / 防火 / 绝缘用量与厚度同步上升。",
    ["厚缓冲泡棉、气凝胶防火片", "云母、厚绝缘片", "密封泡棉、导热垫"],
    ["大电芯膨胀缓冲", "储能模组防火隔离", "储能柜密封、PCS / 逆变器导热"],
    ["大尺寸厚料模切", "整柜密封件、防火隔热整片", "量大、对降本敏感(规模化)"],
    ["大尺寸尺寸稳定、平整度", "厚料排废", "节拍 / 设备幅宽、降本压力"],
    "上大幅宽 + 自动排废设备,主攻大件降本工艺;适合规模化承接,作为放量型重点方向。",
    "储能逻辑与动力不同:更大、更厚、更看成本。拼的是大幅宽设备 + 降本工艺,而非极致精度。")

material_slide(
    13, "方向十", "固态电池 / 钠电 / 复合铜箔的潜在影响",
    "前瞻方向,2026 以小批量 / 中试为主;复合铜箔(PET/PP 镀铜)最可能先落地,需提前储备超薄复合模切能力。",
    ["复合铜箔(PET/PP + 铜)", "固态电解质封装 / 绝缘", "钠电专用绝缘 / 隔热件"],
    ["复合集流体", "固态电池封装绝缘", "钠电模组结构件(中试阶段)"],
    ["超薄复合箔分切 / 模切", "新体系绝缘件打样", "卡位未来、占研发位"],
    ["复合箔极薄,易褶皱 / 分层", "镀层损伤、毛刺、良率低", "技术路线与标准未定"],
    "以『打样 + 联合开发』卡位,不急于投产线;建超薄料工艺预研;属前瞻储备,资源占比宜小而精。",
    "别被概念带节奏:固态 / 钠电短期难放量。最该提前练手的是复合铜箔的超薄加工。")

# P14 材料数据库
overview_slide(
    14, "能力建设 · 数据资产", "模切企业需要建立的材料数据库",
    [("01", "材料基础档案", "牌号 / 供应商 / 规格 / 厚度 / 价格 / 国产替代选项"),
     ("02", "性能参数库", "耐压 / 导热 / 阻燃 / 压缩 / 剥离力 / 耐温区间"),
     ("03", "工艺参数库", "刀模 / 速度 / 压力 / 温度 / 良率对应关系"),
     ("04", "失效案例库", "溢胶 / 掉粉 / 分层 / 翘曲 + 根因与对策"),
     ("05", "验证记录库", "客户 / 认证 / 老化 / 批次试验数据留痕"),
     ("06", "离型 / 胶系匹配库", "剥离力曲线 + 胶系-离型-自动化适配关系")],
    cols=3,
    intro="材料数据库是『方案商化』的地基——它把老师傅脑子里的经验,变成公司可复用、可报价、可承诺的资产。",
    note="强调:数据库不是文档堆,而是能支撑『快速选材 + 报价 + 工艺承诺』的决策工具。先从在用料补全开始。")

# P15 工艺能力储备
overview_slide(
    15, "能力建设 · 工艺储备", "模切企业需要储备的工艺能力",
    [("01", "薄型精密冲切", "≤0.1mm 薄料,毛边 / 套位 / 排废控制"),
     ("02", "多层异步复合", "多材料叠层、套位冲切、层间对位"),
     ("03", "激光切割", "气凝胶 / 复合箔 / 异形,无应力切割"),
     ("04", "厚料模切", "厚泡棉 / 气凝胶 + 回弹补偿"),
     ("05", "自动贴合 / 卷对卷", "连续高速、来料结构化、节拍稳定"),
     ("06", "自动排废 / 取放", "异形整排废、软料自动取放防粘连"),
     ("07", "防粉尘 / 防掉粉", "气凝胶 / 云母封边与粉尘防护"),
     ("08", "在线检测", "漏铜 / 尺寸 / CCD 视觉缺陷拦截")],
    cols=4,
    intro="工艺能力决定你能接哪些高价值订单。下列 8 项,是 2026 高壁垒材料方向的共同入场券。",
    note="把工艺能力与材料方向对应起来:气凝胶→防粉尘+激光;箔复合→多层套位+在线检测;导热→软料低损伤+自动贴合。")

# P16 优先级矩阵
priority_matrix_slide(16)

# P17 重点开发材料清单
material_list_slide(17)

# P18 风险与验证项目
content_slide(
    18, "风险管控 · 验证", "风险与验证项目",
    ("主要风险", RED, DIF_BG, [
        "技术风险:掉粉 / 分层 / 漏铜 / 老化失效 / 尺寸漂移",
        "市场风险:价格战、客户改版、技术路线变更(固态 / 钠电不确定)",
        "供应风险:进口料断供 / 涨价、批次一致性波动"]),
    ("必做验证项目清单", TEAL, SCN_BG, [
        "耐压 / CTI、阻燃 UL94 / GB、导热系数",
        "压缩永久变形(CS)、剥离力 / 持粘、层间结合力",
        "盐雾 / 耐候、高低温循环、耐电解液、低析出 / VOC"]),
    "新材料投产前,是否都过了『小批量验证关卡 + 批次追溯』?哪些验证我们目前做不了、需外部送检?",
    "强调:新材料最大的坑是『打样好、量产飘』。用小批量验证关卡 + 批次追溯把风险挡在产线之外。")

# P19 结论 Top5
conclusion_slide(19)

# P20 总结
summary_slide(20)

# P21 行动计划 / 结尾
action_slide(21)

out = "模切行业新能源领域2026新材料发展方向.pptx"
prs.save(out)
print("OK ->", out, "| slides =", len(prs.slides._sldIdLst))
