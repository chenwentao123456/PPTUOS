# -*- coding: utf-8 -*-
"""
make_sample.py —— 生成 PPTUOS 的 4 个真实感测试样本。

用本机 python-pptx 生成（无网络、无需 Office）：
  test/samples/sample_basic.pptx  16:9  标题+要点+图形，微软雅黑/宋体/Calibri 混排，固定行距
  test/samples/sample_dense.pptx  16:9  密集正文、多字号、固定 18 磅行距、spAutoFit 文本框、表格、图表
  test/samples/sample_4x3.pptx    4:3   老模板迁移风格：主题字体 majorFont/minorFont、占位符、备注、隐藏页
  test/samples/sample_big.pptx    16:9  综合大样本：表格/图表/图片/组合形状/旋转文字/多种字体（默认 12 页）

用法（必须用装了 python-pptx 的解释器）：
  C:\\Users\\tian1\\.dsh\\dsh-runtimes\\dsh-primary-runtime\\dependencies\\python\\python.exe make_sample.py
  ... python.exe make_sample.py --out 其它目录 --big-slides 20

脚本可重复运行，会覆盖同名样本文件；输出为确定性内容（日期固定），便于回归对比。
"""

import argparse
import datetime
import io
import os
import sys
import zipfile

from lxml import etree
from PIL import Image, ImageDraw

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

# 常用颜色
C_DARK = RGBColor(0x22, 0x2B, 0x38)
C_BLUE = RGBColor(0x1F, 0x4E, 0x79)
C_ACCENT = RGBColor(0x2F, 0x6F, 0xEB)
C_RED = RGBColor(0xA6, 0x2B, 0x2B)
C_GRAY = RGBColor(0x59, 0x59, 0x59)
C_LIGHT = RGBColor(0xF3, 0xF1, 0xEA)

SAMPLE_DATE = datetime.date(2026, 11, 28)


# --------------------------------------------------------------------------
# 文本 / 字体工具
# --------------------------------------------------------------------------
def set_run_font(run, name=None, ea=None, size=None, bold=None, italic=None,
                 color=None, underline=None):
    """设置一个 run 的字体。ea 为东亚字体（中文），name 为 latin 字体。

    python-pptx 的 font.name 只写 <a:latin>；中文实际走 <a:ea>，这里一并写入，
    让样本像真实 PowerPoint 文件一样同时含 latin/ea 声明，供引擎扫描。
    """
    if name is not None:
        run.font.name = name
    if ea is not None:
        rPr = run._r.get_or_add_rPr()
        el = rPr.find(qn("a:ea"))
        if el is None:
            el = etree.SubElement(rPr, qn("a:ea"))
            # 按 OOXML 顺序放在 a:latin 之后、a:cs 之前
            latin = rPr.find(qn("a:latin"))
            if latin is not None:
                rPr.remove(el)
                latin.addnext(el)
        el.set("typeface", ea)
    if size is not None:
        run.font.size = size
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if underline is not None:
        run.font.underline = underline
    if color is not None:
        run.font.color.rgb = color


def add_runs(paragraph, segments, default=None):
    """按 [(文本, 字体dict), ...] 往段落追加 run。"""
    default = default or {}
    for text, opts in segments:
        run = paragraph.add_run()
        run.text = text
        merged = dict(default)
        merged.update(opts or {})
        set_run_font(run, **merged)


def add_textbox(slide, left, top, width, height, segments_list, *,
                align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, word_wrap=True,
                auto_size=None, margins=(0.08, 0.05, 0.08, 0.05), fill=None,
                line_color=None, paragraphs_opts=None):
    """添加文本框；segments_list 是段落列表，每段是 run 片段列表。"""
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = word_wrap
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margins[0])
    tf.margin_top = Inches(margins[1])
    tf.margin_right = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    if auto_size is not None:
        tf.auto_size = auto_size
    if fill is not None:
        box.fill.solid()
        box.fill.fore_color.rgb = fill
    if line_color is not None:
        box.line.color.rgb = line_color
        box.line.width = Pt(1)

    for i, segs in enumerate(segments_list):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        opts = (paragraphs_opts[i] if paragraphs_opts and i < len(paragraphs_opts) else {})
        p.alignment = opts.get("align", align)
        if "line_spacing" in opts:
            p.line_spacing = opts["line_spacing"]
        if "space_before" in opts:
            p.space_before = opts["space_before"]
        if "space_after" in opts:
            p.space_after = opts["space_after"]
        if "level" in opts:
            p.level = opts["level"]
        add_runs(p, segs)
    return box


def add_title_text(slide, text, *, font="微软雅黑", ea=None, size=Pt(40),
                   color=C_DARK, bold=True, left=None, top=None,
                   width=None, height=None):
    """在页面顶部放一个标题文本框（不依赖占位符，字体可控）。"""
    left = Inches(0.6) if left is None else left
    top = Inches(0.35) if top is None else top
    width = Inches(12.1) if width is None else width
    height = Inches(0.9) if height is None else height
    return add_textbox(
        slide, left, top, width, height,
        [[(text, dict(name=font, ea=ea or font, size=size, bold=bold, color=color))]],
    )


def add_bullets(slide, items, *, left=Inches(0.8), top=Inches(1.5),
                width=Inches(11.8), height=Inches(5.2), size=Pt(20),
                font="宋体", latin="Calibri", line_spacing=None,
                color=C_DARK):
    """items: [(文本, 级别)]，生成项目符号段落（• 手工加，兼容所有渲染器）。"""
    segs_list = []
    opts = []
    for text, level in items:
        prefix = "•  " if level == 0 else "–  "
        segs_list.append([(prefix + text,
                           dict(name=latin, ea=font, size=size, color=color))])
        o = {"space_after": Pt(6)}
        if line_spacing is not None:
            o["line_spacing"] = line_spacing
        if level:
            o["level"] = level
        opts.append(o)
    return add_textbox(slide, left, top, width, height, segs_list,
                       paragraphs_opts=opts)


def add_rect(slide, left, top, width, height, text, *, fill=C_ACCENT,
             font="微软雅黑", size=Pt(18), color=RGBColor(0xFF, 0xFF, 0xFF),
             shape=MSO_SHAPE.ROUNDED_RECTANGLE, bold=True):
    sp = slide.shapes.add_shape(shape, left, top, width, height)
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill
    sp.line.color.rgb = fill
    tf = sp.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.05)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_runs(p, [(text, dict(name=font, ea=font, size=size, bold=bold, color=color))])
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    return sp


def make_test_image(width, height, kind="banner"):
    """用 Pillow 生成一张纯图形 PNG（不含文字，避免中文字体缺失问题）。"""
    img = Image.new("RGB", (width, height), (240, 244, 250))
    d = ImageDraw.Draw(img)
    if kind == "banner":
        for y in range(height):
            t = y / max(1, height - 1)
            d.line([(0, y), (width, y)],
                   fill=(int(31 + 60 * t), int(78 + 40 * t), int(121 + 50 * t)))
        d.ellipse([width * 0.72, height * 0.15, width * 1.02, height * 0.95],
                  fill=(255, 255, 255))
        d.rectangle([width * 0.06, height * 0.3, width * 0.38, height * 0.42],
                    fill=(255, 214, 102))
    else:  # logo / 装饰图
        d.ellipse([2, 2, width - 2, height - 2], fill=(47, 111, 235))
        d.ellipse([width * 0.25, height * 0.25, width * 0.75, height * 0.75],
                  fill=(255, 255, 255))
        d.rectangle([width * 0.42, height * 0.42, width * 0.58, height * 0.58],
                    fill=(47, 111, 235))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


# --------------------------------------------------------------------------
# 包级后处理（python-pptx 不直接支持的 OOXML 修改）
# --------------------------------------------------------------------------
def _rewrite_zip(path, edit_map):
    """读整个包，替换 edit_map 中列出的 part（保持条目顺序与压缩方式）。"""
    tmp = path + ".tmp"
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w") as zout:
        for item in zin.infolist():
            data = edit_map.get(item.filename, zin.read(item.filename))
            zout.writestr(item, data)
    os.replace(tmp, path)


def set_theme_fonts(path, major, minor):
    """改写 ppt/theme/theme1.xml 的 majorFont/minorFont（含 ea 与 Hans 脚本字体）。

    major/minor: dict(latin=..., ea=...)
    """
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist() if n.startswith("ppt/theme/theme")]
        theme_name = names[0] if names else "ppt/theme/theme1.xml"
        xml = z.read(theme_name)

    root = etree.fromstring(xml)
    ns = {"a": A_NS}
    for tag, spec in (("majorFont", major), ("minorFont", minor)):
        el = root.find(".//a:fontScheme/a:%s" % tag, ns)
        if el is None:
            raise RuntimeError("theme 中找不到 a:%s" % tag)
        latin = el.find("a:latin", ns)
        ea = el.find("a:ea", ns)
        cs = el.find("a:cs", ns)
        if latin is None:
            latin = etree.SubElement(el, qn("a:latin"))
        if ea is None:
            ea = etree.Element(qn("a:ea"))
            latin.addnext(ea)
        if cs is None:
            cs = etree.Element(qn("a:cs"))
            ea.addnext(cs)
        latin.set("typeface", spec.get("latin", ""))
        ea.set("typeface", spec.get("ea", ""))
        cs.set("typeface", spec.get("cs", ""))
        hans = el.find("a:font[@script='Hans']", ns)
        if hans is None:
            hans = etree.Element(qn("a:font"))
            hans.set("script", "Hans")
            eh = el.find("a:font[@script='Hant']", ns)
            if eh is not None:
                eh.addprevious(hans)
            else:
                el.append(hans)
        hans.set("typeface", spec.get("ea", ""))

    new_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                             standalone=True)
    _rewrite_zip(path, {theme_name: new_xml})


def hide_slide(path, slide_no):
    """把第 slide_no 页（1 起）标记为隐藏页：<p:sld ... show="0">。"""
    with zipfile.ZipFile(path) as z:
        pres_xml = z.read("ppt/presentation.xml")
        rels_xml = z.read("ppt/_rels/presentation.xml.rels")

    pres = etree.fromstring(pres_xml)
    rels = etree.fromstring(rels_xml)
    rid2target = {}
    for rel in rels.findall("{%s}Relationship" % PKG_REL_NS):
        rid2target[rel.get("Id")] = rel.get("Target")

    ns = {"p": P_NS, "r": R_NS}
    sld_ids = pres.findall(".//p:sldIdLst/p:sldId", ns)
    if not (1 <= slide_no <= len(sld_ids)):
        raise RuntimeError("隐藏页序号越界：%s" % slide_no)
    rid = sld_ids[slide_no - 1].get("{%s}id" % R_NS)
    target = rid2target[rid]
    if target.startswith("/"):
        target = target[1:]
    elif not target.startswith("ppt/"):
        target = "ppt/" + target
    target = os.path.normpath(target).replace("\\", "/")

    with zipfile.ZipFile(path) as z:
        slide_xml = z.read(target)
    sld = etree.fromstring(slide_xml)
    sld.set("show", "0")
    new_xml = etree.tostring(sld, xml_declaration=True, encoding="UTF-8",
                             standalone=True)
    _rewrite_zip(path, {target: new_xml})


# --------------------------------------------------------------------------
# 样本 1：sample_basic.pptx
# --------------------------------------------------------------------------
def build_basic(out_dir):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "PPTUOS 测试样本 - 基本排版"
    prs.core_properties.author = "PPTUOS QA"
    prs.core_properties.created = datetime.datetime(2026, 11, 28, 9, 0, 0)

    # 封面：占位符标题用微软雅黑，副标题用等线
    s = prs.slides.add_slide(prs.slide_layouts[0])
    title = s.shapes.title
    title.text = ""
    p = title.text_frame.paragraphs[0]
    add_runs(p, [("PPTUOS 测试样本：基本排版",
                  dict(name="微软雅黑", ea="微软雅黑", size=Pt(40), bold=True, color=C_BLUE))])
    sub = s.placeholders[1]
    sub.text = ""
    p = sub.text_frame.paragraphs[0]
    add_runs(p, [("Windows → 统信 UOS 排版兼容性验证", dict(name="等线", ea="等线", size=Pt(22), color=C_GRAY))])

    # 要点页：宋体正文 + Calibri 数字，固定行距 30 磅
    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text_frame.text = ""
    p = s.shapes.title.text_frame.paragraphs[0]
    add_runs(p, [("要点页：字体与固定行距",
                  dict(name="微软雅黑", ea="微软雅黑", size=Pt(32), bold=True, color=C_DARK))])
    items = [
        ("标题使用「微软雅黑」粗体；正文使用「宋体」30 磅固定行距。", 0),
        ("第 1 条：固定磅值行距在字体被替换后最容易串行。", 0),
        ("第 2 条：中英混排时英文数字使用 Calibri，字号 20 磅。", 0),
        ("第 3 条：本页共 4 段，用于检查行高变化是否导致正文互相压盖。", 0),
        ("第 4 条：页脚标注 2026 年 11 月，用于验证数字字形是否改变。", 0),
    ]
    add_bullets(s, items, size=Pt(20), font="宋体", latin="Calibri",
                line_spacing=Pt(30), top=Inches(1.55), height=Inches(5.1))

    # 图形页：矩形 + 圆形 + 箭头 + 线条，字体微软雅黑/Calibri
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "图形与箭头（形状文字也带字体）")
    add_rect(s, Inches(1.0), Inches(2.2), Inches(3.2), Inches(1.3),
             "第一步：诊断", fill=C_ACCENT)
    add_rect(s, Inches(4.9), Inches(2.2), Inches(3.2), Inches(1.3),
             "第二步：映射", fill=RGBColor(0x2E, 0x8B, 0x57))
    add_rect(s, Inches(8.8), Inches(2.2), Inches(3.2), Inches(1.3),
             "第三步：固化", fill=RGBColor(0xB9, 0x77, 0x0E))
    arrow = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(4.25), Inches(2.6),
                               Inches(0.6), Inches(0.5))
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = C_GRAY
    arrow.line.color.rgb = C_GRAY
    line = s.shapes.add_connector(1, Inches(1.0), Inches(4.4), Inches(12.0), Inches(4.4))
    line.line.color.rgb = C_BLUE
    line.line.width = Pt(2.5)
    add_textbox(s, Inches(1.0), Inches(4.7), Inches(11.4), Inches(1.6),
                [[("说明：", dict(name="微软雅黑", ea="微软雅黑", size=Pt(16), bold=True, color=C_DARK)),
                  ("形状、连接线、组合元素的文字同样依赖字体；只改正文占位符不够。", dict(name="宋体", ea="宋体", size=Pt(16), color=C_DARK))]])

    path = os.path.join(out_dir, "sample_basic.pptx")
    prs.save(path)
    return path


# --------------------------------------------------------------------------
# 样本 2：sample_dense.pptx
# --------------------------------------------------------------------------
def build_dense(out_dir):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "PPTUOS 测试样本 - 密集正文"
    prs.core_properties.author = "PPTUOS QA"
    prs.core_properties.created = datetime.datetime(2026, 11, 28, 9, 0, 0)

    long_cn = ("本段用于模拟真实汇报材料中的密集正文。Windows 上按微软雅黑和宋体的行高排好版，"
               "拿到统信 UOS 后字体被替换，若仍保留固定的磅值行距，行与行之间就会互相压住，"
               "形成所谓的“串行”现象。此处刻意使用 18 磅固定行距配合 20 磅及以下字号，"
               "放大字体替换带来的行高差异。")

    # 封面
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text_frame.text = ""
    add_runs(s.shapes.title.text_frame.paragraphs[0],
             [("密集正文与自动调整", dict(name="微软雅黑", ea="微软雅黑", size=Pt(40), bold=True, color=C_RED))])
    s.placeholders[1].text_frame.text = ""
    add_runs(s.placeholders[1].text_frame.paragraphs[0],
             [("固定 18 磅行距 · spAutoFit 文本框 · 表格与图表", dict(name="等线", ea="等线", size=Pt(20), color=C_GRAY))])

    # 密集正文页：spAutoFit 文本框，10 段不同字号
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "密集正文（18 磅固定行距 · 自动调整高度）")
    segs_list = []
    opts = []
    sizes = [Pt(20), Pt(18), Pt(17), Pt(16), Pt(15), Pt(14), Pt(13), Pt(12), Pt(11), Pt(10)]
    for i, size in enumerate(sizes):
        segs_list.append([("第 %d 段（%d 磅）：" % (i + 1, size.pt),
                           dict(name="Calibri", ea="微软雅黑", size=size, bold=True, color=C_BLUE)),
                          ("统信 UOS 缺少微软雅黑时，行高与字宽都会变化，固定行距会挤压相邻行。"
                           + long_cn, dict(name="Calibri", ea="宋体", size=size, color=C_DARK))])
        opts.append({"line_spacing": Pt(18), "space_after": Pt(2)})
    box = add_textbox(s, Inches(0.7), Inches(1.35), Inches(12.0), Inches(5.7),
                      segs_list, auto_size=MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT,
                      paragraphs_opts=opts, fill=RGBColor(0xFB, 0xFC, 0xFE),
                      line_color=RGBColor(0xC9, 0xD4, 0xE6))
    box.name = "密集正文-spAutoFit"

    # 表格页
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "表格（单元格内也固定 18 磅行距）")
    rows, cols = 7, 4
    tbl_shape = s.shapes.add_table(rows, cols, Inches(0.7), Inches(1.5),
                                   Inches(12.0), Inches(4.6))
    table = tbl_shape.table
    headers = ["序号", "项目", "说明（中文较长，用于触发换行）", "数值"]
    for c, h in enumerate(headers):
        cell = table.cell(0, c)
        cell.text = ""
        p = cell.text_frame.paragraphs[0]
        add_runs(p, [(h, dict(name="Calibri", ea="微软雅黑", size=Pt(14), bold=True,
                              color=RGBColor(0xFF, 0xFF, 0xFF)))])
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_BLUE
    data = [
        ("1", "字宽", "微软雅黑的字面比思源黑体略窄，替换后换行位置会改变。", "0.98"),
        ("2", "行高", "固定磅值行距在不同字体下需要的实际行高不一致。", "1.12"),
        ("3", "串行", "行距小于字号时，相邻两行的字形会发生重叠。", "高风险"),
        ("4", "自动调整", "spAutoFit 会根据文字自动撑大文本框，影响周围元素位置。", "是"),
        ("5", "主题字体", "占位符使用 +mj-lt/+mn-ea 引用主题字体，只改正文不够。", "必修"),
        ("6", "表格", "表格单元格的段落行距与字体同样需要处理。", "18 磅"),
    ]
    for r, row in enumerate(data, start=1):
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            p.line_spacing = Pt(18)
            add_runs(p, [(val, dict(name="Calibri", ea="宋体", size=Pt(12), color=C_DARK))])
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF) if r % 2 else RGBColor(0xEF, 0xF3, 0xFA)
    for r in range(rows):
        table.rows[r].height = Inches(0.55)

    # 图表页
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "图表（图表文本使用微软雅黑）")
    chart_data = CategoryChartData()
    chart_data.categories = ["排版固化", "字体映射", "字体随行包", "诊断报告"]
    chart_data.add_series("Windows 打开耗时（秒）", (12.5, 3.2, 2.1, 1.0))
    chart_data.add_series("UOS 打开耗时（秒）", (1.8, 1.6, 1.7, 0.6))
    gframe = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.8),
                                Inches(1.5), Inches(8.0), Inches(5.2), chart_data)
    chart = gframe.chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.font.size = Pt(14)
    chart.font.name = "微软雅黑"
    chart.chart_style = 10
    add_textbox(s, Inches(9.1), Inches(1.6), Inches(3.6), Inches(4.6),
                [[("图表说明：", dict(name="微软雅黑", ea="微软雅黑", size=Pt(16), bold=True, color=C_BLUE))],
                 [("图表内的坐标轴、图例、数据标签都保存了字体名，属于字体扫描的覆盖范围。",
                   dict(name="宋体", ea="宋体", size=Pt(14), color=C_DARK))]],
                paragraphs_opts=[{"space_after": Pt(10)}, {"line_spacing": Pt(22)}])

    path = os.path.join(out_dir, "sample_dense.pptx")
    prs.save(path)
    return path


# --------------------------------------------------------------------------
# 样本 3：sample_4x3.pptx（老模板 + 主题字体 + 备注 + 隐藏页）
# --------------------------------------------------------------------------
def _set_bg(slide, rgb):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb


def build_4x3(out_dir):
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "PPTUOS 测试样本 - 4:3 老模板"
    prs.core_properties.author = "PPTUOS QA"
    prs.core_properties.created = datetime.datetime(2026, 11, 28, 9, 0, 0)

    # 封面（占位符 + 复古配色）
    s = prs.slides.add_slide(prs.slide_layouts[0])
    _set_bg(s, C_LIGHT)
    s.shapes.title.text = ""
    p = s.shapes.title.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_runs(p, [("季度经营分析报告", dict(name="Cambria", ea="华文中宋", size=Pt(40),
                                          bold=True, color=C_RED))])
    sub = s.placeholders[1]
    sub.text = ""
    p = sub.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_runs(p, [("2019 年老模板迁移示例（4:3 · 主题字体）",
                  dict(name="Calibri", ea="楷体", size=Pt(20), color=C_GRAY))])
    add_rect(s, Inches(2.2), Inches(5.9), Inches(5.6), Inches(0.12), "",
             fill=C_RED, shape=MSO_SHAPE.RECTANGLE)

    # 正文页：标题 + 内容占位符（不改字体，走主题字体）
    s = prs.slides.add_slide(prs.slide_layouts[1])
    _set_bg(s, C_LIGHT)
    s.shapes.title.text = "一、经营概况"
    body = s.placeholders[1]
    body.text_frame.word_wrap = True
    tf = body.text_frame
    tf.text = ""
    lines = [
        "营业收入同比增长 12.6%，其中华东区贡献最大。",
        "毛利率 31.2%，较上季度提升 1.4 个百分点。",
        "人员规模保持稳定，人均产出提升 8.3%。",
        "风险提示：原材料价格波动可能影响下季度成本。",
    ]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = Pt(28)
        p.space_after = Pt(4)
        add_runs(p, [(line, dict(name="Calibri", ea="宋体", size=Pt(22), color=C_DARK))])

    # 带备注的页
    s = prs.slides.add_slide(prs.slide_layouts[1])
    _set_bg(s, C_LIGHT)
    s.shapes.title.text = "二、重点工作"
    tf = s.placeholders[1].text_frame
    tf.word_wrap = True
    tf.text = ""
    points = [
        "完成统一办公平台迁移，覆盖 86% 的部门。",
        "建立文档兼容性检查流程，减少跨平台返工。",
        "老模板逐步下线，新模板统一使用开源字体。",
    ]
    for i, line in enumerate(points):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = Pt(26)
        add_runs(p, [(line, dict(name="Calibri", ea="宋体", size=Pt(22), color=C_DARK))])
    s.notes_slide.notes_text_frame.text = (
        "备注：本页演讲者备注应随文件一起迁移。备注页同样包含字体，诊断时不应漏扫。"
        "另：本页用于验证占位符 + 主题字体 + 固定行距的组合。")

    # 隐藏页（放映时不显示）
    s = prs.slides.add_slide(prs.slide_layouts[5])
    _set_bg(s, C_LIGHT)
    s.shapes.title.text = "附：隐藏页（备份数据）"
    add_bullets(s, [
        ("本页被标记为隐藏页，正常放映不显示，但文件内仍存在。", 0),
        ("页数校验时必须把它计算在内。", 0),
        ("字体：黑体 + Times New Roman，用于验证中英混排。", 0),
    ], left=Inches(0.8), top=Inches(1.7), width=Inches(8.4), height=Inches(4.6),
        size=Pt(20), font="黑体", latin="Times New Roman", line_spacing=Pt(26))

    path = os.path.join(out_dir, "sample_4x3.pptx")
    prs.save(path)
    # 主题字体：majorFont 用于标题（华文中宋/Cambria），minorFont 用于正文（宋体/Calibri）
    set_theme_fonts(path, {"latin": "Cambria", "ea": "华文中宋", "cs": "华文中宋"},
                    {"latin": "Calibri", "ea": "宋体", "cs": "宋体"})
    hide_slide(path, 4)
    return path


# --------------------------------------------------------------------------
# 样本 4：sample_big.pptx（综合大样本）
# --------------------------------------------------------------------------
def _add_picture_slide(prs, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "第 %d 页：图片与说明文字" % n)
    banner = make_test_image(1600, 420, "banner")
    s.shapes.add_picture(banner, Inches(0.8), Inches(1.6), width=Inches(7.4))
    logo = make_test_image(400, 400, "logo")
    s.shapes.add_picture(logo, Inches(9.0), Inches(1.7), width=Inches(2.6), height=Inches(2.6))
    add_textbox(s, Inches(0.8), Inches(4.5), Inches(11.8), Inches(2.2),
                [[("图片不依赖字体，是排版固化模式的最终形态；", dict(name="微软雅黑", ea="微软雅黑", size=Pt(18), color=C_DARK))],
                 [("但图片版页面不可编辑，原文件需另存为「原始可编辑」备份。",
                   dict(name="宋体", ea="宋体", size=Pt(18), color=C_DARK))]],
                paragraphs_opts=[{"line_spacing": Pt(30)}, {"line_spacing": Pt(30)}])
    return s


def _add_table_slide(prs, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "第 %d 页：表格与多字体混排" % n)
    table = s.shapes.add_table(6, 5, Inches(0.7), Inches(1.5),
                               Inches(12.0), Inches(4.9)).table
    headers = ["模式", "可编辑", "像素一致", "需要 Office", "适用场景"]
    for c, h in enumerate(headers):
        cell = table.cell(0, c)
        cell.text = ""
        add_runs(cell.text_frame.paragraphs[0],
                 [(h, dict(name="Calibri", ea="微软雅黑", size=Pt(14), bold=True,
                           color=RGBColor(0xFF, 0xFF, 0xFF)))])
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_BLUE
    rows = [
        ("排版固化", "否", "是", "是", "对外发布、只读定稿"),
        ("字体映射", "是", "接近", "否", "还需继续编辑的稿件"),
        ("字体随行包", "是", "等同原生", "否", "内部有字体授权的情形"),
        ("诊断报告", "原样", "—", "否", "先摸底再决定方案"),
        ("旧版 .ppt", "转换后", "—", "是", "先转为 pptx 再处理"),
    ]
    for r, row in enumerate(rows, start=1):
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            p.line_spacing = Pt(20)
            add_runs(p, [(val, dict(name="Calibri", ea=("宋体" if c != 0 else "等线"),
                                    size=Pt(12), color=C_DARK))])
    return s


def _add_chart_slide(prs, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "第 %d 页：图表" % n)
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
    chart_data.add_series("营业收入（万元）", (120, 150, 138, 180))
    chart_data.add_series("毛利（万元）", (38, 49, 44, 61))
    gframe = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(0.8), Inches(1.5),
                                Inches(7.6), Inches(5.2), chart_data)
    chart = gframe.chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.RIGHT
    chart.font.size = Pt(13)
    chart.font.name = "Arial"
    add_textbox(s, Inches(8.7), Inches(1.6), Inches(4.0), Inches(4.8),
                [[("图表说明", dict(name="等线", ea="等线", size=Pt(18), bold=True, color=C_BLUE))],
                 [("图表坐标为 Arial 字体，分类名称为中文，替换字体后可能引起标签变宽。",
                   dict(name="Arial", ea="宋体", size=Pt(14), color=C_DARK))]],
                paragraphs_opts=[{"space_after": Pt(8)}, {"line_spacing": Pt(24)}])
    return s


def _add_group_slide(prs, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "第 %d 页：组合形状与旋转文字" % n)
    try:
        group = s.shapes.add_group_shape()
        shapes = group.shapes
    except Exception:
        group = None
        shapes = s.shapes
    base_l, base_t = Inches(0.9), Inches(1.8)
    colors = [C_ACCENT, C_RED, RGBColor(0x2E, 0x8B, 0x57), C_GRAY]
    labels = ["诊断", "映射", "固化", "随行包"]
    for i, (c, label) in enumerate(zip(colors, labels)):
        left = base_l + Inches(0.35 + i * 2.9) - (Inches(0.9) if group is not None else 0)
        top = base_t + Inches(0.4) - (Inches(1.8) if group is not None else 0)
        sp = shapes.add_shape(MSO_SHAPE.CHEVRON, left, top, Inches(2.4), Inches(1.1))
        sp.fill.solid()
        sp.fill.fore_color.rgb = c
        sp.line.color.rgb = c
        p = sp.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        add_runs(p, [(label, dict(name="微软雅黑", ea="微软雅黑", size=Pt(18), bold=True,
                                  color=RGBColor(0xFF, 0xFF, 0xFF)))])
    # 旋转文字
    box = add_textbox(s, Inches(2.0), Inches(3.6), Inches(8.8), Inches(1.4),
                      [[("旋转 15 度的文字：字体替换后旋转角度不应变化。",
                         dict(name="宋体", ea="宋体", size=Pt(22), bold=True, color=C_RED))]])
    box.rotation = 15
    # 一组小色块（模拟装饰形状）
    for i in range(10):
        sp = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                Inches(1.0 + i * 1.15), Inches(5.6), Inches(0.9), Inches(0.6))
        sp.fill.solid()
        sp.fill.fore_color.rgb = RGBColor(0x2F, 0x6F, 0xEB + i * 2)
        sp.line.fill.background()
    add_textbox(s, Inches(0.9), Inches(6.4), Inches(11.6), Inches(0.8),
                [[("组合形状内部的字体同样会被扫描；组合的坐标变换不应被处理破坏。",
                   dict(name="等线", ea="等线", size=Pt(15), color=C_DARK))]])
    return s


def _add_fontmix_slide(prs, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "第 %d 页：多字体混排（等线/思源黑体/Arial）" % n)
    items = [
        ("等线 Light 标题：如果 UOS 没有等线，会回退到别的黑体。", "Calibri", "等线 Light", Pt(26), True),
        ("思源黑体（Source Han Sans SC）：UOS 常见开源字体，适合作为微软雅黑的替代。", "Calibri", "思源黑体", Pt(22), False),
        ("Arial 英文：Liberation Sans 是度量兼容的开源替代，换行位置基本不变。", "Arial", "宋体", Pt(22), False),
        ("Times New Roman 英文：映射到 Liberation Serif 可保持衬线风格。", "Times New Roman", "宋体", Pt(22), False),
        ("等线正文：细黑体在小字号下笔画较细，替换后观感差异明显。", "Calibri", "等线", Pt(20), False),
        ("黑体 + 楷体混排：楷体属于书法风格，UOS 上可能没有对应开源字体。", "Calibri", "楷体", Pt(20), False),
    ]
    segs_list = []
    opts = []
    for text, latin, ea, size, bold in items:
        segs_list.append([(text, dict(name=latin, ea=ea, size=size, bold=bold,
                                      color=(C_BLUE if bold else C_DARK)))])
        opts.append({"line_spacing": Pt(30), "space_after": Pt(8)})
    add_textbox(s, Inches(0.8), Inches(1.5), Inches(11.8), Inches(5.4),
                segs_list, paragraphs_opts=opts)
    return s


def _add_rotated_slide(prs, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "第 %d 页：旋转文本框与密集小字" % n)
    for i, angle in enumerate((-12, -6, 0, 6, 12)):
        box = add_textbox(s, Inches(1.2 + i * 2.25), Inches(1.9), Inches(2.0), Inches(1.0),
                          [[("旋转 %d°" % angle,
                             dict(name="微软雅黑", ea="微软雅黑", size=Pt(18), bold=True,
                                  color=C_BLUE))]],
                          fill=RGBColor(0xEF, 0xF3, 0xFA),
                          line_color=RGBColor(0xC9, 0xD4, 0xE6))
        box.rotation = angle
    small = []
    for i in range(12):
        small.append([("小字第 %02d 行：10 磅正文用于压力测试，固定行距 12 磅，行距小于字号。"
                       % (i + 1), dict(name="Calibri", ea="宋体", size=Pt(10), color=C_DARK))])
    add_textbox(s, Inches(0.8), Inches(3.2), Inches(11.9), Inches(3.8),
                small, paragraphs_opts=[{"line_spacing": Pt(12)} for _ in range(12)])
    return s


def build_big(out_dir, big_slides=12):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "PPTUOS 测试样本 - 综合大文件"
    prs.core_properties.author = "PPTUOS QA"
    prs.core_properties.created = datetime.datetime(2026, 11, 28, 9, 0, 0)

    # 封面
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text_frame.text = ""
    add_runs(s.shapes.title.text_frame.paragraphs[0],
             [("综合大样本：多页 · 多字体 · 多元素",
               dict(name="微软雅黑", ea="微软雅黑", size=Pt(36), bold=True, color=C_BLUE))])
    s.placeholders[1].text_frame.text = ""
    add_runs(s.placeholders[1].text_frame.paragraphs[0],
             [("用于性能测试与批处理验证（默认 12 页，可用 --big-slides 生成更多）",
               dict(name="等线", ea="等线", size=Pt(18), color=C_GRAY))])

    # 目录页
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "目录")
    toc = ["文字与段落排版", "表格与图表", "图片与组合形状", "多字体混排",
           "旋转元素与密集小字", "结束页"]
    add_bullets(s, [("第 %d 部分：%s" % (i + 2, t), 0) for i, t in enumerate(toc)],
                size=Pt(20), font="宋体", latin="Calibri", line_spacing=Pt(34),
                top=Inches(1.6), height=Inches(5.2))

    # 文字页
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "文字与段落排版")
    add_bullets(s, [
        ("本页使用微软雅黑标题 + 宋体正文 + Calibri 数字。", 0),
        ("第一段：固定行距 26 磅，字号 20 磅，用于观察行高压盖。", 0),
        ("第二段：中英混排 Mixed Text 与数字 1234567890。", 0),
        ("第三段：较长的中文段落会自动换行，换行位置随字体宽度变化。", 1),
        ("第四段：项目符号为手工字符，不依赖符号字体。", 1),
    ], size=Pt(20), font="宋体", latin="Calibri", line_spacing=Pt(26),
        top=Inches(1.5), height=Inches(5.2))

    # 表格页
    _add_table_slide(prs, 4)
    # 图表页
    _add_chart_slide(prs, 5)
    # 图片页
    _add_picture_slide(prs, 6)
    # 组合形状页
    _add_group_slide(prs, 7)
    # 多字体页
    _add_fontmix_slide(prs, 8)
    # 旋转文字页
    _add_rotated_slide(prs, 9)
    # 性能压力页
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_text(s, "性能压力页：40 个文本框")
    for i in range(40):
        row, col = divmod(i, 8)
        add_textbox(s, Inches(0.55 + col * 1.55), Inches(1.35 + row * 1.35),
                    Inches(1.45), Inches(1.15),
                    [[("框 %02d" % (i + 1), dict(name=("Calibri" if i % 2 else "微软雅黑"),
                                                 ea=("等线" if i % 3 else "宋体"),
                                                 size=Pt(11), color=C_DARK))]],
                    margins=(0.02, 0.02, 0.02, 0.02),
                    fill=RGBColor(0xF7, 0xF9, 0xFC))
    # 结束页
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text_frame.text = ""
    add_runs(s.shapes.title.text_frame.paragraphs[0],
             [("谢谢观看", dict(name="微软雅黑", ea="微软雅黑", size=Pt(44), bold=True, color=C_BLUE))])
    s.placeholders[1].text_frame.text = ""
    add_runs(s.placeholders[1].text_frame.paragraphs[0],
             [("PPTUOS · Windows → 统信 UOS", dict(name="等线", ea="等线", size=Pt(20), color=C_GRAY))])

    # 若要求更多页，追加多字体/文字页副本（内容不同，页数可控）
    extra = max(0, big_slides - len(prs.slides))
    for k in range(extra):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        add_title_text(s, "补充页 %d：批量内容" % (k + 1))
        add_bullets(s, [
            ("补充页用于把页数扩到目标值，验证批次处理与进度回调。", 0),
            ("字体：黑体 + Times New Roman + 楷体。", 0),
            ("固定行距 24 磅，字号 18 磅。", 0),
        ], size=Pt(18), font="黑体", latin="Times New Roman", line_spacing=Pt(24),
            top=Inches(1.6), height=Inches(4.8))

    path = os.path.join(out_dir, "sample_big.pptx")
    prs.save(path)
    return path


# --------------------------------------------------------------------------
# 自检与摘要
# --------------------------------------------------------------------------
def scan_summary(path):
    """粗略扫描样本：页数、体积、字体名、固定行距数、spAutoFit 数。"""
    with zipfile.ZipFile(path) as z:
        slides = sorted(n for n in z.namelist()
                        if n.startswith("ppt/slides/slide") and n.endswith(".xml"))
        fonts = {}
        spcpts = 0
        autofit = 0
        for name in z.namelist():
            if not name.endswith(".xml"):
                continue
            if not (name.startswith("ppt/slides/") or name.startswith("ppt/theme/")):
                continue
            data = z.read(name)
            try:
                root = etree.fromstring(data)
            except etree.XMLSyntaxError:
                continue
            for el in root.iter("{%s}latin" % A_NS):
                t = (el.get("typeface") or "").strip()
                if t and not t.startswith("+"):
                    fonts[t] = fonts.get(t, 0) + 1
            for el in root.iter("{%s}ea" % A_NS):
                t = (el.get("typeface") or "").strip()
                if t and not t.startswith("+"):
                    fonts[t] = fonts.get(t, 0) + 1
            spcpts += len(root.findall(".//{%s}lnSpc/{%s}spcPts" % (A_NS, A_NS)))
            autofit += len(root.findall(".//{%s}spAutoFit" % A_NS))
        return {
            "slides": len(slides),
            "bytes": os.path.getsize(path),
            "fonts": fonts,
            "spcpts": spcpts,
            "spauto": autofit,
        }


def main():
    parser = argparse.ArgumentParser(description="生成 PPTUOS 测试样本")
    parser.add_argument("--out", default=os.path.join(os.path.dirname(os.path.abspath(__file__)), "samples"),
                        help="输出目录（默认 test/samples）")
    parser.add_argument("--big-slides", type=int, default=12,
                        help="sample_big 的目标页数（默认 12；SPEC 建议 20+ 时可传 20）")
    args = parser.parse_args()

    out_dir = os.path.abspath(args.out)
    os.makedirs(out_dir, exist_ok=True)

    builders = [
        ("sample_basic.pptx", lambda: build_basic(out_dir)),
        ("sample_dense.pptx", lambda: build_dense(out_dir)),
        ("sample_4x3.pptx", lambda: build_4x3(out_dir)),
        ("sample_big.pptx", lambda: build_big(out_dir, max(3, args.big_slides))),
    ]

    print("PPTUOS 测试样本生成")
    print("输出目录：%s" % out_dir)
    print("=" * 78)
    ok = True
    for label, fn in builders:
        try:
            path = fn()
        except Exception as exc:  # 失败也要给出可读信息
            print("[FAIL] %s 生成失败：%s: %s" % (label, type(exc).__name__, exc))
            ok = False
            continue
        info = scan_summary(path)
        # 用 python-pptx 重新打开，确认包有效
        reopened = Presentation(path)
        pages = len(reopened.slides)
        print("[OK] %-18s 页数=%-3d 体积=%7.1f KB 重开=通过" %
              (label, pages, info["bytes"] / 1024.0))
        print("     字体(%d)：%s" % (len(info["fonts"]), "、".join(sorted(info["fonts"]))))
        print("     固定行距段落(spcPts)=%d  spAutoFit=%d" % (info["spcpts"], info["spauto"]))
    print("=" * 78)
    if not ok:
        print("部分样本生成失败，请检查上面的错误信息。")
        return 1
    print("全部样本生成完成。建议随后用 PowerPoint 打开每个样本确认可正常渲染。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
