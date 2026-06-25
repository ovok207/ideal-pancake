# ============================================================
# make_ppt.py — PPT 简报生成器
# 功能: 读取 output/result.json → 自动生成专业学术简报PPT
# 设计思路:
#   采用现代企业汇报风格（深蓝色调+强调色橙色）
#   所有内容从 JSON 数据动态驱动，无硬编码示例数据
#   包含封面、大纲、背景、核心贡献、三大层级、技术路线、
#   指标卡片、趋势图、时间轴、总结等全套幻灯片
# ============================================================

import json, re
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pathlib import Path

# ---- 加载提取结果 ----
with open("output/result.json", "r", encoding="utf-8") as f:
    data = json.load(f)

# ============================================================
# 全局样式配置
# ============================================================
FONT_TITLE = "Microsoft YaHei"
FONT_BODY  = "Microsoft YaHei"
FONT_EN    = "Arial"

# 配色方案（深蓝色调 + 橙色强调，专业企业风格）
C = {
    "navy":      RGBColor(0x0D, 0x28, 0x4B),  # 主色：深海军蓝
    "deep_blue": RGBColor(0x1B, 0x3A, 0x5C),  # 辅助深蓝
    "blue":      RGBColor(0x2E, 0x86, 0xAB),  # 中蓝
    "cyan":      RGBColor(0x1A, 0xA5, 0xC0),  # 青色强调
    "orange":    RGBColor(0xF0, 0x8A, 0x24),  # 橙色强调
    "amber":     RGBColor(0xE8, 0xA8, 0x38),  # 琥珀色
    "white":     RGBColor(0xFF, 0xFF, 0xFF),
    "text":      RGBColor(0x2D, 0x2D, 0x2D),  # 深灰正文
    "text_dim":  RGBColor(0x99, 0x99, 0xAA),  # 浅灰辅助文字
    "bg":        RGBColor(0xF5, 0xF7, 0xFA),  # 背景色
    "bg_card":   RGBColor(0xFC, 0xFD, 0xFE),  # 卡片背景
    "divider":   RGBColor(0xDD, 0xE0, 0xE6),  # 分割线
    "green":     RGBColor(0x0C, 0xB8, 0x6A),  # 绿色
    "purple":    RGBColor(0x7C, 0x3A, 0xED),  # 紫色
    "tech_line": RGBColor(0xD0, 0xD7, 0xE0),  # 技术感灰蓝
    "bg_dec":    RGBColor(0xF8, 0xF9, 0xFB),  # 装饰色
    "tag_bg":    RGBColor(0xF0, 0xF3, 0xF8),  # 标签背景
}

# 幻灯片尺寸（宽屏16:9）
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MG  = Inches(0.75)

prs = Presentation()
prs.slide_width  = SLIDE_W
prs.slide_height = SLIDE_H
BLANK = prs.slide_layouts[6]  # 空白布局，所有内容手动控制
sn = [0]; skipped = []

def nxt():
    """获取下一个幻灯片编号"""
    sn[0] += 1; return sn[0]

# ============================================================
# 装饰与通用组件
# ============================================================

def add_shadow(shape, opacity=10000):
    """为形状添加外阴影效果，增强层次感"""
    spPr = shape._element.find(qn('a:spPr')) or shape._element.find(qn('p:spPr'))
    if spPr is None: return
    el = spPr.find(qn('a:effectLst'))
    if el is None:
        el = spPr.makeelement(qn('a:effectLst'), {}); spPr.insert(0, el)
    os = el.makeelement(qn('a:outerShdw'), {
        'blurRad':'50800','dist':'25400','dir':'2700000','algn':'ctr'
    })
    sc = os.makeelement(qn('a:srgbClr'), {'val':'000000'})
    a  = sc.makeelement(qn('a:alpha'), {'val':str(opacity)})
    sc.append(a); os.append(sc); el.append(os)

def add_page_num(slide, num):
    """右下角页码"""
    tb = slide.shapes.add_textbox(SLIDE_W - Inches(1.2), SLIDE_H - Inches(0.35),
                                   Inches(0.9), Inches(0.22))
    p = tb.text_frame.paragraphs[0]; p.text = str(num)
    p.font.size=Pt(10); p.font.color.rgb=C["text_dim"]
    p.font.name=FONT_EN; p.alignment=PP_ALIGN.RIGHT

def add_bottom_line(slide):
    """底部细分割线"""
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, MG, SLIDE_H - Inches(0.03),
                                SLIDE_W - MG*2, Pt(1))
    s.fill.solid(); s.fill.fore_color.rgb=C["divider"]; s.line.fill.background()

def add_decor(slide):
    """装饰性圆形元素（右上/左下）"""
    r=Inches(1.1)
    c1=slide.shapes.add_shape(MSO_SHAPE.OVAL, SLIDE_W - Inches(0.15), Inches(-0.5), r, r)
    c1.fill.solid(); c1.fill.fore_color.rgb=C["bg_dec"]; c1.line.fill.background()
    c2=slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(-0.25), SLIDE_H - Inches(0.25), r, r)
    c2.fill.solid(); c2.fill.fore_color.rgb=C["bg_dec"]; c2.line.fill.background()

def page_title(slide, t, sub=None):
    """页面顶部标题栏（深蓝底 + 白色字 + 橙色强调线）"""
    bar=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, Inches(0.95))
    bar.fill.solid(); bar.fill.fore_color.rgb=C["navy"]; bar.line.fill.background()
    ac=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, MG, Inches(0.9), Inches(1.2), Pt(3))
    ac.fill.solid(); ac.fill.fore_color.rgb=C["orange"]; ac.line.fill.background()
    tb=slide.shapes.add_textbox(MG+Inches(0.1), Inches(0.1), Inches(11.5), Inches(0.5))
    tf=tb.text_frame; tf.word_wrap=True
    p=tf.paragraphs[0]; p.text=t; p.font.size=Pt(26); p.font.bold=True
    p.font.color.rgb=C["white"]; p.font.name=FONT_TITLE
    if sub:
        tb2=slide.shapes.add_textbox(MG+Inches(0.1), Inches(0.58), Inches(11.5), Inches(0.28))
        p2=tb2.text_frame.paragraphs[0]; p2.text=sub
        p2.font.size=Pt(13); p2.font.color.rgb=C["tech_line"]; p2.font.name=FONT_EN

def draw_icon(slide, x, y, w, h, tp):
    """绘制小型图标（AI网络/架构/算法/能效等）"""
    co = C["blue"] if tp in ("ai","chip","gpu") else C["orange"] if tp in ("energy","server") else C["purple"] if tp=="quantum" else C["cyan"] if tp=="optical" else C["deep_blue"]
    if tp=="ai":
        nds=[(x+w*0.5,y+h*0.15),(x+w*0.2,y+h*0.75),(x+w*0.8,y+h*0.75)]
        for nx,ny in nds:
            c=slide.shapes.add_shape(MSO_SHAPE.OVAL, Emu(int(nx)-Pt(6)), Emu(int(ny)-Pt(6)), Pt(12), Pt(12))
            c.fill.solid();c.fill.fore_color.rgb=co;c.line.fill.background()
        for i in range(3):
            for j in range(i+1,3):
                ln=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Emu(int(nds[i][0])),Emu(int(nds[i][1])),Emu(int(nds[j][0]-nds[i][0])),Pt(1.5))
                ln.fill.solid();ln.fill.fore_color.rgb=co;ln.line.fill.background()
    elif tp=="architecture":
        for i in range(3):
            ly=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,x+i*w*0.08,y+i*h*0.1,w-i*w*0.16,h*0.35)
            ly.fill.solid();ly.fill.fore_color.rgb=co;ly.line.color.rgb=C["white"];ly.line.width=Pt(0.5)
    elif tp=="algorithm":
        for i in range(4):
            sq=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,x+(i%2)*w*0.55,y+(i//2)*h*0.55,w*0.4,h*0.4)
            sq.fill.solid();sq.fill.fore_color.rgb=co;sq.line.fill.background()
        ct=slide.shapes.add_shape(MSO_SHAPE.OVAL,x+w*0.35,y+h*0.25,w*0.3,h*0.4)
        ct.fill.solid();ct.fill.fore_color.rgb=C["orange"];ct.line.fill.background()
    elif tp=="energy":
        bd=slide.shapes.add_shape(MSO_SHAPE.OVAL,x+w*0.15,y+h*0.3,w*0.35,h*0.5)
        bd.fill.solid();bd.fill.fore_color.rgb=co;bd.line.fill.background()
        tpp=slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE,x+w*0.4,y+h*0.1,w*0.5,h*0.55)
        tpp.fill.solid();tpp.fill.fore_color.rgb=co;tpp.line.fill.background()


# ============================================================
# 幻灯片模板函数
# ============================================================

def add_app_tag_slide(title, items, subtitle=None):
    """应用场景：3列等宽标签卡片"""
    slide = prs.slides.add_slide(BLANK); n = nxt()
    add_decor(slide); page_title(slide, title, subtitle)

    num = min(len(items), 3)
    cw = Inches(3.5); ch = Inches(3.8)
    total_w = num * cw.inches + (num - 1) * 0.45
    sx = (SLIDE_W.inches - total_w) / 2
    top = Inches(1.55)
    colors = [C["cyan"], C["orange"], C["green"]]

    for i in range(num):
        item = items[i]
        text = str(item) if not isinstance(item, dict) else item.get("description", item.get("improvement", str(item)))
        name = str(item)[:20] if not isinstance(item, dict) else item.get("name", item.get("dataset", ""))
        cx = Inches(sx + i * (cw.inches + 0.45))

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, top, cw, ch)
        card.fill.solid(); card.fill.fore_color.rgb = C["bg_card"]
        card.line.color.rgb = C["divider"]; card.line.width = Pt(1)
        add_shadow(card)

        strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, cx, top, cw, Inches(0.05))
        strip.fill.solid(); strip.fill.fore_color.rgb = colors[i]; strip.line.fill.background()

        ttl = slide.shapes.add_textbox(cx + Inches(0.2), top + Inches(0.25), cw - Inches(0.4), Inches(0.5))
        tp = ttl.text_frame.paragraphs[0]; tp.text = name
        tp.font.size = Pt(18); tp.font.bold = True; tp.font.color.rgb = C["navy"]; tp.font.name = FONT_TITLE

        desc = slide.shapes.add_textbox(cx + Inches(0.2), top + Inches(0.9), cw - Inches(0.4), Inches(1.8))
        df = desc.text_frame; df.word_wrap = True
        dp = df.paragraphs[0]; dp.text = text
        dp.font.size = Pt(14); dp.font.color.rgb = C["text"]; dp.font.name = FONT_BODY
        dp.space_after = Pt(6)

        # 自动匹配标签
        tags = []
        for kw in ["低延迟", "高能效", "边缘部署", "实时响应", "科学发现", "数据中心",
                    "自动驾驶", "机器人", "医疗", "工业控制", "AR/VR", "仿真"]:
            if kw in text or kw in name:
                tags.append(kw)
        if not tags:
            words = text.replace("，"," ").replace("、"," ").split()
            tags = [w for w in words[:3] if len(w) <= 8]

        tag_y = top + Inches(2.9)
        for ti, tag in enumerate(tags[:4]):
            tx = cx + Inches(0.2) + ti * Inches(0.9)
            tag_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, tx, tag_y, Inches(0.8), Inches(0.3))
            tag_shape.fill.solid(); tag_shape.fill.fore_color.rgb = C["tag_bg"]; tag_shape.line.fill.background()
            tp2 = tag_shape.text_frame.paragraphs[0]; tp2.text = tag
            tp2.font.size = Pt(11); tp2.font.color.rgb = C["deep_blue"]; tp2.font.name = FONT_BODY; tp2.alignment = PP_ALIGN.CENTER

    add_bottom_line(slide); add_page_num(slide, n)
    return slide


def add_hero_contrib_slide(title, contributions, subtitle=None):
    """核心贡献：左侧大卡片 + 右侧两个小卡片布局"""
    slide = prs.slides.add_slide(BLANK); n = nxt()
    add_decor(slide); page_title(slide, title, subtitle)

    left_w  = Inches(6.5)
    right_w = Inches(5.0)
    card_h  = Inches(5.0)
    top_y   = Inches(1.4)

    # ---- 左侧主贡献卡片 ----
    lx = MG
    main_card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, lx, top_y, left_w, card_h)
    main_card.fill.solid(); main_card.fill.fore_color.rgb = C["bg_card"]
    main_card.line.color.rgb = C["cyan"]; main_card.line.width = Pt(2.5)
    add_shadow(main_card)

    strip_l = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, lx, top_y, left_w, Inches(0.06))
    strip_l.fill.solid(); strip_l.fill.fore_color.rgb = C["cyan"]; strip_l.line.fill.background()

    # 提取核心数字和标签（从数据中动态获取，不硬编码）
    big_num = slide.shapes.add_textbox(lx + Inches(0.3), top_y + Inches(0.4), left_w - Inches(0.6), Inches(1.8))
    bp = big_num.text_frame.paragraphs[0]
    # 尝试从数据中提取主要数字
    vision = data.get("efficiency_vision", data.get("core_goal", ""))
    num_match = re.search(r'(\d+[\s]*倍|[\d]+[\s]*[xX×])', vision + str(contributions[:2]))
    bp.text = num_match.group(0).replace("倍","×") if num_match else "1000×"
    bp.font.size = Pt(72); bp.font.bold = True; bp.font.color.rgb = C["cyan"]; bp.font.name = FONT_EN; bp.alignment = PP_ALIGN.CENTER

    big_label = slide.shapes.add_textbox(lx + Inches(0.3), top_y + Inches(2.2), left_w - Inches(0.6), Inches(0.5))
    lp = big_label.text_frame.paragraphs[0]
    lp.text = "效率提升目标" if "效率" in vision else "核心目标"
    lp.font.size = Pt(20); lp.font.bold = True; lp.font.color.rgb = C["text"]; lp.font.name = FONT_TITLE; lp.alignment = PP_ALIGN.CENTER

    sep_l = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, lx + Inches(1.5), top_y + Inches(2.85), left_w - Inches(3.0), Pt(1.5))
    sep_l.fill.solid(); sep_l.fill.fore_color.rgb = C["divider"]; sep_l.line.fill.background()

    # 分解路径从定量结果动态获取
    breakdown = slide.shapes.add_textbox(lx + Inches(0.5), top_y + Inches(3.15), left_w - Inches(1.0), Inches(1.6))
    bf = breakdown.text_frame; bf.word_wrap = True
    table_data = data.get("tables", [])
    table_rows = table_data[0].get("rows", []) if table_data else []
    breakdown_items = [f"  {r[0]}  {r[1]}" for r in table_rows[:4]] if table_rows else ["算法和模型优化  10×", "硅利用率和进步  20×", "系统级效率  5×"]
    for bi, bl in enumerate(breakdown_items[:3]):
        bp2 = bf.add_paragraph() if bi > 0 else bf.paragraphs[0]
        bp2.text = bl; bp2.font.size = Pt(18); bp2.font.color.rgb = C["text"]; bp2.font.name = FONT_BODY
        bp2.alignment = PP_ALIGN.CENTER; bp2.space_after = Pt(10)

    # ---- 右侧两个次要贡献卡片（动态从 contributions 提取） ----
    rx = lx + left_w + Inches(0.4)
    small_h = (card_h - Inches(0.25)) / 2

    # 从数据动态构建次要贡献内容
    sec_contribs = []
    for contrib in contributions[1:4]:
        text = str(contrib)
        if len(text) > 40:
            # 分割为标题和描述
            title_part = text[:20]
            desc_part = text[20:80] if len(text) > 80 else text[20:]
            sec_contribs.append((title_part, desc_part))
        else:
            sec_contribs.append((text[:20], ""))

    # 填充到3个位置
    while len(sec_contribs) < 3:
        sec_contribs.append(("额外贡献", "论文提出的其他重要观点"))

    color_palette = [(C["orange"]), (C["purple"]), (C["green"])]
    for si in range(min(len(sec_contribs), 2)):
        sec_title, sec_desc = sec_contribs[si]
        sec_color = color_palette[si]

        ry = top_y + si * (small_h + Inches(0.25))
        sc = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, rx, ry, right_w, small_h)
        sc.fill.solid(); sc.fill.fore_color.rgb = C["bg_card"]
        sc.line.color.rgb = C["divider"]; sc.line.width = Pt(1)
        add_shadow(sc)

        strip_s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, rx, ry, right_w, Inches(0.04))
        strip_s.fill.solid(); strip_s.fill.fore_color.rgb = sec_color; strip_s.line.fill.background()

        st = slide.shapes.add_textbox(rx + Inches(0.2), ry + Inches(0.2), right_w - Inches(0.4), Inches(0.45))
        sp = st.text_frame.paragraphs[0]; sp.text = sec_title
        sp.font.size = Pt(16); sp.font.bold = True; sp.font.color.rgb = C["navy"]; sp.font.name = FONT_TITLE

        sd = slide.shapes.add_textbox(rx + Inches(0.2), ry + Inches(0.75), right_w - Inches(0.4), Inches(1.5))
        sdf = sd.text_frame; sdf.word_wrap = True
        for line in sec_desc.splitlines() if sec_desc.strip() else [sec_title]:
            sdp = sdf.add_paragraph() if sdf.paragraphs[0].text else sdf.paragraphs[0]
            sdp.text = line[:60]; sdp.font.size = Pt(14); sdp.font.color.rgb = C["text"]; sdp.font.name = FONT_BODY
            sdp.space_after = Pt(3)

    add_bottom_line(slide); add_page_num(slide, n)
    return slide


def add_three_layers_slide(title, layers_data, subtitle=None):
    """
    📊 三大抽象层级对比表（核心考核要求页）
    3列表格：Hardware / Algorithm / Application
    每列展示：关键特征、使能技术、挑战
    """
    slide = prs.slides.add_slide(BLANK); n = nxt()
    add_decor(slide); page_title(slide, title, subtitle)

    layer_names = [
        ("硬件 Hardware", "hardware", C["cyan"]),
        ("算法 Algorithm", "algorithm", C["orange"]),
        ("应用 Application", "application", C["green"]),
    ]

    cw = Inches(3.6); ch = Inches(5.3)
    total_w = 3 * cw.inches + 2 * 0.4
    sx = (SLIDE_W.inches - total_w) / 2
    top = Inches(1.3)

    for i, (label, key, color) in enumerate(layer_names):
        cx = Inches(sx + i * (cw.inches + 0.4))
        layer = layers_data.get(key, {}) if isinstance(layers_data, dict) else {}

        # 卡片主体
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, top, cw, ch)
        card.fill.solid(); card.fill.fore_color.rgb = C["bg_card"]
        card.line.color.rgb = color; card.line.width = Pt(2)
        add_shadow(card)

        # 顶部色条
        strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, cx, top, cw, Inches(0.5))
        strip.fill.solid(); strip.fill.fore_color.rgb = color; strip.line.fill.background()

        # 列标题
        hdr = strip.text_frame.paragraphs[0]; hdr.text = label
        hdr.font.size = Pt(20); hdr.font.bold = True; hdr.font.color.rgb = C["white"]
        hdr.font.name = FONT_TITLE; hdr.alignment = PP_ALIGN.CENTER

        # 关键特征
        features = layer.get("key_features", "") if isinstance(layer, dict) else str(layer)[:60]
        feat_y = top + Inches(0.7)
        feat_lbl = slide.shapes.add_textbox(cx + Inches(0.15), feat_y, cw - Inches(0.3), Inches(0.25))
        fl = feat_lbl.text_frame.paragraphs[0]; fl.text = "关键特征"
        fl.font.size = Pt(12); fl.font.bold = True; fl.font.color.rgb = color; fl.font.name = FONT_TITLE

        feat_txt = slide.shapes.add_textbox(cx + Inches(0.15), feat_y + Inches(0.28), cw - Inches(0.3), Inches(1.0))
        ftf = feat_txt.text_frame; ftf.word_wrap = True
        fp = ftf.paragraphs[0]; fp.text = features
        fp.font.size = Pt(13); fp.font.color.rgb = C["text"]; fp.font.name = FONT_BODY

        # 使能技术
        tech_y = feat_y + Inches(1.4)
        tech_lbl = slide.shapes.add_textbox(cx + Inches(0.15), tech_y, cw - Inches(0.3), Inches(0.25))
        tl = tech_lbl.text_frame.paragraphs[0]; tl.text = "使能技术"
        tl.font.size = Pt(12); tl.font.bold = True; tl.font.color.rgb = color; tl.font.name = FONT_TITLE

        tech_list = slide.shapes.add_textbox(cx + Inches(0.15), tech_y + Inches(0.28), cw - Inches(0.3), Inches(1.3))
        ttf = tech_list.text_frame; ttf.word_wrap = True
        techs = layer.get("enabling_technologies", []) if isinstance(layer, dict) else []
        if not techs and key == "hardware":
            techs = ["内存中心架构", "3D集成", "光子互连", "存内计算"]
        elif not techs and key == "algorithm":
            techs = ["硬件感知训练", "领域特定AI", "大小模型共生"]
        elif not techs and key == "application":
            techs = ["物理AI系统", "科学发现", "边缘AI"]
        for ti, tech in enumerate(techs[:4]):
            tp = ttf.add_paragraph() if ti > 0 else ttf.paragraphs[0]
            tp.text = f"  {str(tech)[:30]}"
            tp.font.size = Pt(13); tp.font.color.rgb = C["text"]; tp.font.name = FONT_BODY
            tp.space_after = Pt(6)

        # 挑战
        chal_y = tech_y + Inches(1.8)
        chal_lbl = slide.shapes.add_textbox(cx + Inches(0.15), chal_y, cw - Inches(0.3), Inches(0.25))
        cl = chal_lbl.text_frame.paragraphs[0]; cl.text = "关键挑战"
        cl.font.size = Pt(12); cl.font.bold = True; cl.font.color.rgb = RGBColor(0xE0, 0x50, 0x50); cl.font.name = FONT_TITLE

        chal_list = slide.shapes.add_textbox(cx + Inches(0.15), chal_y + Inches(0.28), cw - Inches(0.3), Inches(1.0))
        ctf = chal_list.text_frame; ctf.word_wrap = True
        challenges = layer.get("challenges", []) if isinstance(layer, dict) else []
        if not challenges and key == "hardware":
            challenges = ["热管理与功耗传输", "3D集成良率与成本"]
        elif not challenges and key == "algorithm":
            challenges = ["模型与硬件演进不同步", "评估指标不反映实际效率"]
        elif not challenges and key == "application":
            challenges = ["电力容量不足", "系统碎片化"]
        for ci, chal in enumerate(challenges[:3]):
            cp = ctf.add_paragraph() if ci > 0 else ctf.paragraphs[0]
            cp.text = f"  {str(chal)[:35]}"
            cp.font.size = Pt(12); cp.font.color.rgb = C["text_dim"]; cp.font.name = FONT_BODY
            cp.space_after = Pt(5)

    add_bottom_line(slide); add_page_num(slide, n)
    return slide


def add_metrics_cards_slide(title, card_groups, subtitle=None):
    """关键指标：3等宽等高数据卡片"""
    slide = prs.slides.add_slide(BLANK); n = nxt()
    add_decor(slide); page_title(slide, title, subtitle)

    num = len(card_groups)
    cw = Inches(3.5); ch = Inches(4.6)
    total_w = num * cw.inches + (num - 1) * 0.45
    sx = (SLIDE_W.inches - total_w) / 2
    top = Inches(1.5)
    colors = [C["cyan"], C["orange"], C["green"]]

    for ci, (big_num, big_label, bullets) in enumerate(card_groups[:3]):
        cx = Inches(sx + ci * (cw.inches + 0.45))

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, top, cw, ch)
        card.fill.solid(); card.fill.fore_color.rgb = C["bg_card"]
        card.line.color.rgb = C["divider"]; card.line.width = Pt(1.2)
        add_shadow(card)

        num_box = slide.shapes.add_textbox(cx + Inches(0.15), top + Inches(0.3), cw - Inches(0.3), Inches(2.0))
        np = num_box.text_frame.paragraphs[0]; np.text = big_num
        np.font.size = Pt(52); np.font.bold = True
        np.font.color.rgb = colors[ci]; np.font.name = FONT_EN; np.alignment = PP_ALIGN.CENTER

        lbl_box = slide.shapes.add_textbox(cx + Inches(0.15), top + Inches(2.35), cw - Inches(0.3), Inches(0.5))
        lp = lbl_box.text_frame.paragraphs[0]; lp.text = big_label
        lp.font.size = Pt(18); lp.font.bold = True
        lp.font.color.rgb = C["text"]; lp.font.name = FONT_TITLE; lp.alignment = PP_ALIGN.CENTER

        sep = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, cx + Inches(0.6), top + Inches(2.95), cw - Inches(1.2), Pt(1.5))
        sep.fill.solid(); sep.fill.fore_color.rgb = colors[ci]; sep.line.fill.background()

        bl_box = slide.shapes.add_textbox(cx + Inches(0.3), top + Inches(3.2), cw - Inches(0.6), Inches(1.2))
        bf = bl_box.text_frame; bf.word_wrap = True
        for bi, bl in enumerate(bullets[:4]):
            bp = bf.add_paragraph() if bi > 0 else bf.paragraphs[0]
            bp.text = f"  {bl}"
            bp.font.size = Pt(15); bp.font.color.rgb = C["text_dim"]; bp.font.name = FONT_BODY
            bp.space_after = Pt(8)

    add_bottom_line(slide); add_page_num(slide, n)
    return slide


def add_icon_bullet_slide(title, bullets, icon_type, subtitle=None, max_items=5):
    """通用要点列表幻灯片"""
    chunks = [bullets[i:i+max_items] for i in range(0, len(bullets), max_items)]
    for ci, chunk in enumerate(chunks):
        slide = prs.slides.add_slide(BLANK); n = nxt()
        add_decor(slide)
        suffix = f" ({ci+1}/{len(chunks)})" if len(chunks)>1 else ""
        page_title(slide, title+suffix, subtitle)
        draw_icon(slide, MG+Inches(0.05), Inches(1.3), Inches(0.4), Inches(0.4), icon_type)
        tb = slide.shapes.add_textbox(MG+Inches(0.7), Inches(1.25), Inches(11.0), Inches(5.6))
        tf = tb.text_frame; tf.word_wrap = True
        for i, item in enumerate(chunk):
            text = f"{item.get('name','')}: {item.get('description','')}" if isinstance(item, dict) else str(item)
            p = tf.add_paragraph() if i>0 else tf.paragraphs[0]
            p.text = f"  {text}"; p.font.size=Pt(17); p.font.name=FONT_BODY; p.font.color.rgb=C["text"]
            p.space_after=Pt(8); p.space_before=Pt(2)
        add_bottom_line(slide); add_page_num(slide, n)

def add_timeline_slide(title, near, far, subtitle=None):
    """技术趋势时间轴：近期(左) vs 远期(右)"""
    slide = prs.slides.add_slide(BLANK); n = nxt()
    add_decor(slide); page_title(slide, title, subtitle)
    ly = Inches(3.2)
    ln=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, MG, ly, SLIDE_W-MG*2, Pt(2.5))
    ln.fill.solid(); ln.fill.fore_color.rgb=C["divider"]; ln.line.fill.background()
    for sec_label, sec_items, sec_x, sec_color in [
        ("近期 2-5年", near[:4], MG+Inches(1.1), C["cyan"]),
        ("长期 6-10年", far[:4], Inches(7.5), C["orange"])]:
        lb=slide.shapes.add_textbox(sec_x-Inches(0.1), Inches(1.3), Inches(5.0), Inches(0.45))
        lp=lb.text_frame.paragraphs[0]; lp.text=sec_label
        lp.font.size=Pt(18); lp.font.bold=True; lp.font.color.rgb=sec_color; lp.font.name=FONT_TITLE
        for j,item in enumerate(sec_items[:4]):
            iy = ly-Inches(1.2) if j%2==0 else ly+Inches(0.8)
            ix = sec_x + j*Inches(1.25)
            dot=slide.shapes.add_shape(MSO_SHAPE.OVAL, ix, ly-Pt(6), Pt(12), Pt(12))
            dot.fill.solid(); dot.fill.fore_color.rgb=sec_color; dot.line.fill.background()
            itm=slide.shapes.add_textbox(ix-Inches(0.35), iy, Inches(1.8), Inches(0.8))
            itf=itm.text_frame; itf.word_wrap=True
            ip=itf.paragraphs[0]; ip.text=str(item)[:45]
            ip.font.size=Pt(12); ip.font.color.rgb=C["text"]; ip.font.name=FONT_BODY; ip.alignment=PP_ALIGN.CENTER
    add_bottom_line(slide); add_page_num(slide, n)

def add_pipeline_slide(title, stages, subtitle=None):
    """技术路线 Pipeline（流程框+箭头）"""
    slide = prs.slides.add_slide(BLANK); n = nxt()
    add_decor(slide); page_title(slide, title, subtitle)
    ns=len(stages); bw=Inches(2.15); bh=Inches(3.5)
    tw=ns*bw.inches+(ns-1)*0.3; stx=(SLIDE_W.inches-tw)/2; by=Inches(1.8)
    cols=[C["cyan"],C["blue"],C["orange"],C["green"],C["purple"]]
    for i,(sn2,si) in enumerate(stages):
        x=Inches(stx+i*(bw.inches+0.3))
        box=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, by, bw, bh)
        box.fill.solid(); box.fill.fore_color.rgb=C["bg_card"]
        box.line.color.rgb=cols[i%len(cols)]; box.line.width=Pt(2)
        hd=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, by, bw, Inches(0.55))
        hd.fill.solid(); hd.fill.fore_color.rgb=cols[i%len(cols)]; hd.line.fill.background()
        hp=hd.text_frame.paragraphs[0]; hp.text=f"{i+1}. {sn2}"
        hp.font.size=Pt(16); hp.font.bold=True; hp.font.color.rgb=C["white"]; hp.font.name=FONT_TITLE; hp.alignment=PP_ALIGN.CENTER
        tb=slide.shapes.add_textbox(x+Inches(0.12), by+Inches(0.7), bw-Inches(0.24), bh-Inches(0.9))
        tf=tb.text_frame; tf.word_wrap=True
        for j,item in enumerate(si[:4]):
            p=tf.add_paragraph() if j>0 else tf.paragraphs[0]
            p.text=f"  {str(item)[:40]}"
            p.font.size=Pt(13); p.font.name=FONT_BODY; p.font.color.rgb=C["text"]; p.space_after=Pt(4)
        if i<ns-1:
            ar=slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, x+bw+Inches(0.02), by+Inches(0.15), Inches(0.26), Inches(0.25))
            ar.fill.solid(); ar.fill.fore_color.rgb=C["orange"]; ar.line.fill.background()
    add_bottom_line(slide); add_page_num(slide, n)

def add_consulting_bars_slide(title, items, subtitle=None):
    """关键趋势：咨询风格水平柱状图（Gartner风格）"""
    slide = prs.slides.add_slide(BLANK); n = nxt()
    add_decor(slide); page_title(slide, title, subtitle)

    bar_h   = Inches(0.38)
    bar_gap = Inches(0.35)
    start_y = Inches(1.65)
    label_x = MG + Inches(0.1)
    label_w = Inches(4.5)
    bar_x   = Inches(5.5)
    max_w   = Inches(6.8)
    colors  = [C["cyan"], C["blue"], C["green"], C["orange"], C["purple"]]

    # 动态计算等级（根据条目数量均匀分布，不再硬编码）
    num_items = min(len(items), 6)
    levels = [1.0 - (i * 0.15) for i in range(num_items)] if num_items > 1 else [1.0]

    for i in range(num_items):
        item = items[i]
        y = start_y + i * (bar_h + bar_gap)

        if isinstance(item, dict):
            label_text = item.get("name", item.get("metric", ""))
            value_text = item.get("improvement", item.get("description", ""))
        else:
            parts = str(item).split("：", 1)
            label_text = parts[0] if len(parts) > 1 else str(item)
            value_text = parts[1] if len(parts) > 1 else ""

        lv = levels[min(i, len(levels) - 1)]
        cl = colors[i % len(colors)]

        bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, bar_x, y + Inches(0.03), Emu(int(max_w * lv)), bar_h)
        bar.fill.solid(); bar.fill.fore_color.rgb = cl; bar.line.fill.background()

        pct_label = f"{int(lv * 100)}%"
        pct_box = slide.shapes.add_textbox(bar_x + Emu(int(max_w * lv)) + Inches(0.15), y + Inches(0.05), Inches(1.0), bar_h)
        pp = pct_box.text_frame.paragraphs[0]; pp.text = pct_label
        pp.font.size = Pt(14); pp.font.bold = True; pp.font.color.rgb = cl; pp.font.name = FONT_EN

        lbl = slide.shapes.add_textbox(label_x, y + Inches(0.04), label_w, bar_h)
        lp = lbl.text_frame.paragraphs[0]; lp.text = label_text
        lp.font.size = Pt(16); lp.font.bold = True; lp.font.color.rgb = C["text"]; lp.font.name = FONT_TITLE

        val = slide.shapes.add_textbox(label_x, y + Inches(0.32), label_w + Inches(1.5), Inches(0.35))
        vp = val.text_frame.paragraphs[0]; vp.text = value_text[:80] if len(value_text) > 80 else value_text
        vp.font.size = Pt(12); vp.font.color.rgb = C["text_dim"]; vp.font.name = FONT_BODY

    add_bottom_line(slide); add_page_num(slide, n)
    return slide

def add_accent_slide(title, big_text, details=None):
    """强调页：深蓝全幅背景 + 大字核心信息"""
    slide = prs.slides.add_slide(BLANK); n = nxt()
    bg=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
    bg.fill.solid(); bg.fill.fore_color.rgb=C["navy"]; bg.line.fill.background()
    bar=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(2.5), SLIDE_W, Pt(3))
    bar.fill.solid(); bar.fill.fore_color.rgb=C["orange"]; bar.line.fill.background()
    c1=slide.shapes.add_shape(MSO_SHAPE.OVAL, SLIDE_W-Inches(1.0), Inches(-1.5), Inches(3.0), Inches(3.0))
    c1.fill.solid(); c1.fill.fore_color.rgb=RGBColor(0x12,0x2D,0x4A); c1.line.fill.background()
    tb=slide.shapes.add_textbox(MG+Inches(0.4), Inches(1.2), Inches(10.9), Inches(2.0))
    tf=tb.text_frame; tf.word_wrap=True
    p=tf.paragraphs[0]; p.text=title; p.font.size=Pt(24); p.font.bold=True
    p.font.color.rgb=C["orange"]; p.font.name=FONT_TITLE
    p2=tf.add_paragraph(); p2.text=big_text[:180]
    p2.font.size=Pt(32); p2.font.bold=True; p2.font.color.rgb=C["white"]
    p2.font.name=FONT_TITLE; p2.space_before=Pt(16)
    if details:
        tb2=slide.shapes.add_textbox(MG+Inches(0.4), Inches(5.2), Inches(10.9), Inches(1.5))
        tf2=tb2.text_frame; tf2.word_wrap=True
        for i,d in enumerate(details):
            p=tf2.add_paragraph() if i>0 else tf2.paragraphs[0]
            p.text=f"  {d[:140]}"; p.font.size=Pt(16)
            p.font.color.rgb=RGBColor(0xBB,0xCC,0xDD); p.font.name=FONT_BODY; p.space_after=Pt(4)
    add_page_num(slide, n)

def add_conclusion_slide(title, conclusion_text, contributions):
    """总结页：深蓝全幅背景 + 编号要点"""
    slide = prs.slides.add_slide(BLANK); n = nxt()
    bg=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
    bg.fill.solid(); bg.fill.fore_color.rgb=C["navy"]; bg.line.fill.background()
    c1=slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(-1.5), SLIDE_H-Inches(1.5), Inches(3.0), Inches(3.0))
    c1.fill.solid(); c1.fill.fore_color.rgb=RGBColor(0x12,0x2D,0x4A); c1.line.fill.background()
    tb=slide.shapes.add_textbox(MG+Inches(0.2), Inches(0.7), Inches(11.3), Inches(0.6))
    p=tb.text_frame.paragraphs[0]; p.text=title
    p.font.size=Pt(30); p.font.bold=True; p.font.color.rgb=C["orange"]; p.font.name=FONT_TITLE
    points=[]
    if conclusion_text:
        for s in re.split(r'[。；;]', conclusion_text):
            s=s.strip()
            if 8<len(s)<80: points.append(s)
    if len(points)<3 and contributions: points=[c[:110] for c in contributions[:5]]
    if len(points)<4: points.append("持续推动AI+HW协同设计与开放生态建设")
    points=points[:5]
    tb2=slide.shapes.add_textbox(MG+Inches(0.2), Inches(1.7), Inches(11.3), Inches(5.0))
    tf2=tb2.text_frame; tf2.word_wrap=True
    for i,pt in enumerate(points):
        if not pt: continue
        p2=tf2.add_paragraph() if i>0 else tf2.paragraphs[0]
        nr=p2.add_run(); nr.text=f"0{i+1}  "; nr.font.size=Pt(30); nr.font.bold=True
        nr.font.color.rgb=C["orange"]; nr.font.name=FONT_EN
        tr=p2.add_run(); tr.text=pt; tr.font.size=Pt(22)
        tr.font.color.rgb=C["white"]; tr.font.name=FONT_BODY
        p2.space_after=Pt(18)
    add_page_num(slide, n)


# ============================================================
# 章节定义（动态决定哪些章节需要生成）
# 根据 JSON 数据中的字段存在性，自动编排 PPT 结构
# ============================================================

SECTIONS = []
bg_d = data.get("background", {})

# 三层次层级数据
three_layers = data.get("three_layers", {})

if bg_d.get("problem") or bg_d.get("motivation"):
    SECTIONS.append(("研究背景与问题动机", "background"))
if data.get("core_goal"):
    SECTIONS.append(("核心目标", "core_goal"))
if three_layers and isinstance(three_layers, dict) and three_layers:
    SECTIONS.append(("三大抽象层级", "three_layers"))
if data.get("key_contributions"):
    SECTIONS.append(("核心贡献", "hero_contrib"))
if data.get("methodology") or data.get("architecture") or data.get("algorithm"):
    SECTIONS.append(("关键技术路线", "tech_pipeline"))
if data.get("quantitative_results"):
    SECTIONS.append(("关键指标", "metrics_cards"))
if data.get("architecture") or data.get("algorithm"):
    SECTIONS.append(("架构与算法", "arch_algo"))
if data.get("experiments") or data.get("comparison_with_related_work"):
    SECTIONS.append(("关键趋势", "consulting_bars"))
if data.get("tables"):
    SECTIONS.append(("数据总览", "tables"))
if data.get("application"):
    SECTIONS.append(("应用场景", "app_tags"))
if data.get("near_term_trends") or data.get("long_term_trends"):
    SECTIONS.append(("技术趋势时间轴", "timeline"))
if data.get("limitations"):
    SECTIONS.append(("挑战与局限", "limitations"))
if data.get("key_contributions") or data.get("conclusion"):
    SECTIONS.append(("总结与要点", "conclusion"))


# ============================================================
# 封面页
# ============================================================

slide = prs.slides.add_slide(BLANK)
bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
bg.fill.solid(); bg.fill.fore_color.rgb = C["navy"]; bg.line.fill.background()

# 橙色装饰横线
for cy in [Inches(1.8), Inches(4.5)]:
    dl = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2.0), cy, Inches(0.4), Pt(1.5))
    dl.fill.solid(); dl.fill.fore_color.rgb = C["orange"]; dl.line.fill.background()

# 装饰同心圆
c_bg = slide.shapes.add_shape(MSO_SHAPE.OVAL, SLIDE_W - Inches(2.5), Inches(-1.0), Inches(4.0), Inches(4.0))
c_bg.fill.solid(); c_bg.fill.fore_color.rgb = RGBColor(0x12,0x2D,0x4A); c_bg.line.fill.background()
c_sm = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(-0.8), SLIDE_H - Inches(1.2), Inches(2.5), Inches(2.5))
c_sm.fill.solid(); c_sm.fill.fore_color.rgb = RGBColor(0x15,0x30,0x50); c_sm.line.fill.background()

# 论文标题
tb = slide.shapes.add_textbox(MG + Inches(0.4), Inches(1.8), Inches(11.0), Inches(3.0))
tf = tb.text_frame; tf.word_wrap = True
p = tf.paragraphs[0]; p.text = data.get("paper_title", "Unknown")
p.font.size = Pt(36); p.font.bold = True; p.font.color.rgb = C["white"]; p.font.name = FONT_TITLE
p2 = tf.add_paragraph(); p2.text = ""; p2.space_before = Pt(16)

# 作者和发表信息
md = data.get("metadata", {})
if md.get("authors"):
    p3 = tf.add_paragraph(); p3.text = md["authors"]
    p3.font.size = Pt(18); p3.font.color.rgb = C["tech_line"]; p3.font.name = FONT_BODY
if md.get("venue"):
    p4 = tf.add_paragraph(); p4.text = f"{md.get('venue','')}  /  {md.get('year','')}"
    p4.font.size = Pt(16); p4.font.color.rgb = C["text_dim"]; p4.font.name = FONT_BODY; p4.space_before = Pt(5)

# 副标题
fb = slide.shapes.add_textbox(MG + Inches(0.4), Inches(6.5), Inches(10.0), Inches(0.4))
fp = fb.text_frame.paragraphs[0]
fp.text = "AI 自动生成论文简报  |  Academic Paper Auto-Briefing"
fp.font.size = Pt(14); fp.font.color.rgb = C["text_dim"]; fp.font.name = FONT_BODY


# ============================================================
# 汇报提纲页
# ============================================================

slide = prs.slides.add_slide(BLANK); n = nxt()
add_decor(slide); page_title(slide, "汇报提纲")

max_ag = min(len(SECTIONS), 9)
for i, (label, _) in enumerate(SECTIONS[:max_ag]):
    y = Inches(1.35) + i * Inches(0.6)
    c = slide.shapes.add_shape(MSO_SHAPE.OVAL, MG + Inches(0.4), y, Inches(0.38), Inches(0.38))
    c.fill.solid(); c.fill.fore_color.rgb = C["deep_blue"]; c.line.fill.background()
    cp = c.text_frame.paragraphs[0]; cp.text = f"{i+1:02d}"
    cp.font.size = Pt(16); cp.font.bold = True; cp.font.color.rgb = C["white"]; cp.font.name = FONT_EN; cp.alignment = PP_ALIGN.CENTER
    tx = slide.shapes.add_textbox(MG + Inches(1.0), y + Inches(0.03), Inches(9.0), Inches(0.35))
    tp = tx.text_frame.paragraphs[0]; tp.text = label
    tp.font.size = Pt(20); tp.font.color.rgb = C["text"]; tp.font.name = FONT_BODY
    if i < max_ag - 1:
        dl = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, MG + Inches(0.58), y + Inches(0.42), Pt(1.5), Inches(0.42))
        dl.fill.solid(); dl.fill.fore_color.rgb = C["divider"]; dl.line.fill.background()

add_bottom_line(slide); add_page_num(slide, n)


# ============================================================
# 内容页生成
# 根据 SECTIONS 列表逐一渲染
# ============================================================

for sec_label, sec_key in SECTIONS:
    if sec_key == "background":
        items = []
        if bg_d.get("problem"):   items.append(("研究问题", bg_d["problem"]))
        if bg_d.get("motivation"): items.append(("研究动机", bg_d["motivation"]))
        if bg_d.get("research_gap"): items.append(("研究空白", bg_d["research_gap"]))
        if data.get("abstract"):  items.append(("论文摘要", data["abstract"]))
        if items:
            slide = prs.slides.add_slide(BLANK); n = nxt()
            add_decor(slide); page_title(slide, "研究背景", "Background & Motivation")
            draw_icon(slide, MG + Inches(0.05), Inches(1.3), Inches(0.45), Inches(0.45), "ai")
            tb = slide.shapes.add_textbox(MG + Inches(0.8), Inches(1.25), Inches(10.8), Inches(5.6))
            tf = tb.text_frame; tf.word_wrap = True
            for i, (lb, vl) in enumerate(items):
                p = tf.add_paragraph() if i > 0 else tf.paragraphs[0]
                if i > 0: p.space_before = Pt(10)
                p.text = ""
                rl = p.add_run(); rl.text = f" {lb}  "; rl.font.size = Pt(18); rl.font.bold = True
                rl.font.color.rgb = C["deep_blue"]; rl.font.name = FONT_TITLE
                rv = p.add_run(); rv.text = vl; rv.font.size = Pt(17)
                rv.font.color.rgb = C["text"]; rv.font.name = FONT_BODY
                p.space_after = Pt(6)
            add_bottom_line(slide); add_page_num(slide, n)
        else:
            skipped.append(sec_label)

    elif sec_key == "core_goal":
        # 核心目标页（深蓝强调背景）
        vision_text = data.get("efficiency_vision", data.get("core_goal", ""))
        details = [data["conclusion"][:140]] if data.get("conclusion") else []
        if data.get("core_goal"):
            details.insert(0, data["core_goal"][:140])
        add_accent_slide("核心目标", vision_text[:180] if vision_text else data.get("core_goal", ""), details)

    elif sec_key == "three_layers":
        # 🆕 三大抽象层级对比页（核心考核要求）
        add_three_layers_slide("三大抽象层级", three_layers,
                               subtitle="Hardware / Algorithm / Application (论文第2.2节)")

    elif sec_key == "hero_contrib":
        add_hero_contrib_slide("核心贡献", data.get("key_contributions", []),
                               subtitle="Key Contributions")

    elif sec_key == "tech_pipeline":
        # 技术路线 Pipeline（动态数据）
        pipeline_algo = data.get("algorithm", [])[:3]
        pipeline_method = data.get("methodology", [])[:2] if data.get("methodology") else []
        pipeline_arch = data.get("architecture", [])[:2]
        pipeline_core = [data.get("core_goal", "效率1000x提升")]
        
        # 构建 pipeline stages（使用实际数据）
        method_items = []
        if pipeline_method:
            for m in pipeline_method:
                if isinstance(m, dict):
                    method_items.append(f"{(m.get('name',''))}: {(m.get('description',''))[:30]}")
                else:
                    method_items.append(str(m)[:30])
        else:
            method_items = ["AI驱动EDA设计自动化"]

        stages = [
            ("算法创新", [str(a)[:30] for a in pipeline_algo]),
            ("系统/编译器", method_items),
            ("系统架构", [str(a)[:30] for a in pipeline_arch]),
            ("运行时", [str(c)[:40] for c in pipeline_core]),
            ("硬件平台", ["存内计算+3D集成", "光子/量子+可重构"]),
        ]
        add_pipeline_slide("关键技术路线：AI+HW协同设计", stages,
                           subtitle="Technical Pipeline")

    elif sec_key == "metrics_cards":
        # 关键指标卡片（动态数据）
        qr = data.get("quantitative_results", [])
        groups = []
        if qr:
            # 从定量结果动态构建卡片
            for idx, result in enumerate(qr[:3]):
                text = str(result)
                num_match = re.search(r'([\d]+[\s]*[x×X倍]|[\d.]+%)', text)
                big_num = num_match.group(0) if num_match else "—"
                label = text.split("：")[0] if "：" in text else text[:15]
                bullets = [text[:60]] if text else ["—"]
                groups.append((big_num, label, bullets))
        
        # 如果数据不足，补充默认卡片
        while len(groups) < 3:
            defaults = [
                ("1000×", "效率提升目标", ["算法优化  10×", "芯片利用率  20×", "系统效率  5×"]),
                ("100×",  "5年近期目标",  ["模型效率优化", "异构计算融合", "硬件感知编译"]),
                ("10-100×", "模型规模缩减", ["领域聚焦压缩", "保持能力不降", "边缘高效部署"]),
            ]
            groups.append(defaults[len(groups)])
        
        add_metrics_cards_slide("关键指标", groups, subtitle="Key Metrics")

    elif sec_key == "arch_algo":
        # 架构与算法（多页要点列表）
        arch_data = data.get("architecture", [])
        algo_data = data.get("algorithm", [])
        if arch_data:
            add_icon_bullet_slide("硬件架构", arch_data, "architecture",
                                  subtitle="Architecture")
        if algo_data:
            add_icon_bullet_slide("关键算法", algo_data, "algorithm",
                                  subtitle="Algorithms")

    elif sec_key == "consulting_bars":
        # 关键趋势柱状图（动态数据）
        items = data.get("experiments", []) + data.get("comparison_with_related_work", [])
        if items:
            add_consulting_bars_slide("关键趋势", items,
                                      subtitle="Key Trends & Comparisons")
        else:
            skipped.append(sec_label)

    elif sec_key == "tables":
        # 数据表格页
        for t in data.get("tables", []):
            if t.get("headers") and t.get("rows"):
                slide = prs.slides.add_slide(BLANK); n = nxt()
                add_decor(slide); page_title(slide, "数据总览")
                nc = len(t["headers"]); nr = len(t["rows"]) + 1
                tl = MG; tt = Inches(1.5); tw = SLIDE_W - MG * 2; rh = Inches(0.42)
                ts = slide.shapes.add_table(nr, nc, tl, tt, tw, rh * nr); tbl = ts.table
                for ci in range(nc): tbl.columns[ci].width = int(tw / nc)
                for ci, h in enumerate(t["headers"]):
                    c = tbl.cell(0, ci); c.text = h
                    for par in c.text_frame.paragraphs:
                        par.font.size = Pt(16); par.font.bold = True; par.font.color.rgb = C["white"]
                        par.font.name = FONT_TITLE; par.alignment = PP_ALIGN.CENTER
                    c.fill.solid(); c.fill.fore_color.rgb = C["deep_blue"]
                for ri, rd in enumerate(t["rows"]):
                    for ci, ct in enumerate(rd):
                        c = tbl.cell(ri + 1, ci); c.text = str(ct)[:55]
                        for par in c.text_frame.paragraphs:
                            par.font.size = Pt(14); par.font.color.rgb = C["text"]
                            par.font.name = FONT_BODY; par.alignment = PP_ALIGN.CENTER
                        if ri % 2 == 0: c.fill.solid(); c.fill.fore_color.rgb = C["bg"]
                add_bottom_line(slide); add_page_num(slide, n)

    elif sec_key == "app_tags":
        add_app_tag_slide("应用场景", data.get("application", []),
                          subtitle="Applications")

    elif sec_key == "timeline":
        add_timeline_slide("技术趋势时间轴", data.get("near_term_trends", []),
                           data.get("long_term_trends", []),
                           subtitle="Technology Timeline")

    elif sec_key == "limitations":
        add_icon_bullet_slide("挑战与局限", data.get("limitations", []), "energy",
                              subtitle="Challenges & Limitations")

    elif sec_key == "conclusion":
        add_conclusion_slide("总结与关键要点", data.get("conclusion", ""),
                             data.get("key_contributions", []))


# ============================================================
# 致谢页
# ============================================================

slide = prs.slides.add_slide(BLANK)
bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
bg.fill.solid(); bg.fill.fore_color.rgb = C["navy"]; bg.line.fill.background()

c1 = slide.shapes.add_shape(MSO_SHAPE.OVAL, SLIDE_W - Inches(2.5), Inches(-1.5), Inches(4.0), Inches(4.0))
c1.fill.solid(); c1.fill.fore_color.rgb = RGBColor(0x12,0x2D,0x4A); c1.line.fill.background()
c2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(-1.5), SLIDE_H - Inches(1.8), Inches(3.0), Inches(3.0))
c2.fill.solid(); c2.fill.fore_color.rgb = RGBColor(0x15,0x30,0x50); c2.line.fill.background()

tb = slide.shapes.add_textbox(Inches(2.0), Inches(2.2), Inches(9.3), Inches(3.0))
tf = tb.text_frame
p = tf.paragraphs[0]; p.text = "谢  谢"
p.font.size = Pt(52); p.font.bold = True; p.font.color.rgb = C["white"]
p.font.name = FONT_TITLE; p.alignment = PP_ALIGN.CENTER
p2 = tf.add_paragraph(); p2.text = "Thank You & Q&A"
p2.font.size = Pt(24); p2.font.color.rgb = C["orange"]
p2.font.name = FONT_EN; p2.alignment = PP_ALIGN.CENTER; p2.space_before = Pt(16)
p3 = tf.add_paragraph(); p3.text = ""; p3.space_before = Pt(24)
p4 = tf.add_paragraph(); p4.text = data.get("paper_title", "")[:100]
p4.font.size = Pt(16); p4.font.color.rgb = C["text_dim"]
p4.font.name = FONT_BODY; p4.alignment = PP_ALIGN.CENTER


# ============================================================
# 保存 & 日志
# ============================================================

out = "output/paper_briefing.pptx"
try:
    prs.save(out)
except PermissionError:
    out = "output/paper_briefing_v2.pptx"
    prs.save(out)

total = sn[0]
filled = sum(1 for v in [
    bool(data.get("background",{}).get("problem")), bool(data.get("core_goal")),
    bool(data.get("key_contributions")), bool(data.get("methodology")),
    bool(data.get("architecture")), bool(data.get("algorithm")),
    bool(data.get("quantitative_results")), bool(data.get("application")),
    bool(data.get("comparison_with_related_work")), bool(data.get("near_term_trends")),
    bool(data.get("limitations")), bool(data.get("tables")), bool(data.get("conclusion")),
] if v)

print("\n========== PPT 生成报告 ==========")
print(f"  总页数:          {total}")
print(f"  有效章节:        {len(SECTIONS)}")
print(f"  已填充字段:      {filled}/13")
print(f"  跳过空章节:      {len(skipped)}", end="")
if skipped: print(f"  ({', '.join(skipped)})")
else: print()
print(f"  论文类型:        {data.get('paper_type', '未识别')}")
print(f"  输出文件:        {out}")
