# -*- coding: utf-8 -*-
"""
皮肤病理报告系统 - 快速入门操作手册 PDF 生成脚本 (v8.1 标准 SOP 版)
定位：纯临床实操标准作业程序 (SOP)，聚焦“需要做什么、怎么做、不能做什么”，
      语言通俗简练，配系统流程图与脱敏 WebUI 实景标注截图。
"""

import argparse
import os
import sys

from PIL import Image as PILImage, ImageDraw, ImageFont
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    HRFlowable,
    Image,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# ================= 1. 字体与配色 =================
FONT_REG = "C:/Windows/Fonts/msyh.ttc"
FONT_BOLD = "C:/Windows/Fonts/msyhbd.ttc"
if not os.path.exists(FONT_REG):
    FONT_REG = "C:/Windows/Fonts/simhei.ttf"
    FONT_BOLD = FONT_REG

pdfmetrics.registerFont(TTFont("YaHei", FONT_REG))
pdfmetrics.registerFont(TTFont("YaHeiBold", FONT_BOLD))

NAVY = colors.HexColor("#1E3A5F")
BLUE = colors.HexColor("#2563EB")
LIGHT_BLUE = colors.HexColor("#EFF6FF")
GREEN = colors.HexColor("#15803D")
LIGHT_GREEN = colors.HexColor("#F0FDF4")
RED = colors.HexColor("#B91C1C")
LIGHT_RED = colors.HexColor("#FEF2F2")
AMBER = colors.HexColor("#B45309")
LIGHT_AMBER = colors.HexColor("#FFFBEB")
DARK_TEXT = colors.HexColor("#1F2937")
GRAY_TEXT = colors.HexColor("#4B5563")
BORDER_GRAY = colors.HexColor("#CBD5E1")
ROW_ALT = colors.HexColor("#F8FAFC")


def _pil_font(size, bold=False):
    path = FONT_BOLD if bold else FONT_REG
    try:
        return ImageFont.truetype(path, size)
    except Exception:
        return ImageFont.load_default()


# ================= 2. 矢量级简明示意图生成 =================
def create_workflow_diagram(out_path):
    """生成 6 步全流程极简看板图"""
    W, H = 1600, 360
    img = PILImage.new("RGB", (W, H), "#FFFFFF")
    draw = ImageDraw.Draw(img)

    f_title = _pil_font(26, bold=True)
    f_step = _pil_font(22, bold=True)
    f_desc = _pil_font(18, bold=False)

    draw.text((40, 20), "日常工作 6 步极简总览（按从左到右顺序完成）", fill="#1E3A5F", font=f_title)

    steps = [
        ("1. 点图标进入", "双击桌面快捷方式\n自动拉起网页\n(有后台不重开)", "#2563EB", "#EFF6FF"),
        ("2. 登记建档", "选前缀点自动编号\n填信息与图数(1-9)\n建初稿与照片夹", "#0284C7", "#F0F9FF"),
        ("3. 放图出初稿", "照片放入对应目录\n勾选常用诊断词条\n生成并预览报告", "#0D9488", "#F0FDFA"),
        ("4. 复核/挂起", "无误直接点归档\n需重切进报告审核\n支持审后自动归档", "#D97706", "#FFFBEB"),
        ("5. 加做组化", "如加做免疫组化\n进独立组化页签\n生成第二份报告", "#7C3AED", "#F5F3FF"),
        ("6. 输出与收尾", "批量打印/签名单\n历史按日随时查改\n下班点停止系统", "#15803D", "#F0FDF4"),
    ]

    box_w, box_h = 228, 220
    start_x, gap = 36, 30
    y0 = 86

    for idx, (title, body, border_hex, bg_hex) in enumerate(steps):
        x0 = start_x + idx * (box_w + gap)
        x1, y1 = x0 + box_w, y0 + box_h
        draw.rounded_rectangle([x0, y0, x1, y1], radius=14, fill=bg_hex, outline=border_hex, width=3)
        draw.rounded_rectangle([x0, y0, x1, y0 + 50], radius=14, fill=border_hex)
        draw.rectangle([x0, y0 + 30, x1, y0 + 50], fill=border_hex)
        draw.text((x0 + 16, y0 + 11), title, fill="#FFFFFF", font=f_step)
        draw.multiline_text((x0 + 16, y0 + 68), body, fill="#1F2937", font=f_desc, spacing=10)

        if idx < len(steps) - 1:
            ax0, ax1 = x1 + 4, x1 + gap - 4
            ay = y0 + box_h // 2
            draw.line([(ax0, ay), (ax1 - 6, ay)], fill="#64748B", width=4)
            draw.polygon([(ax1, ay), (ax1 - 10, ay - 7), (ax1 - 10, ay + 7)], fill="#64748B")

    img.save(out_path, "PNG")
    return out_path


def create_layout_diagram(out_path):
    """生成 1-9 张图 1 页纸紧凑排版示意图"""
    W, H = 1500, 320
    img = PILImage.new("RGB", (W, H), "#FFFFFF")
    draw = ImageDraw.Draw(img)

    f_title = _pil_font(24, bold=True)
    f_sub = _pil_font(20, bold=True)
    f_small = _pil_font(17, bold=False)

    draw.text((30, 14), "图文排版速览：系统按 1-9 张图自动切换行列比例，尽量保证 1 页 A4 打完", fill="#1E3A5F", font=f_title)

    cards = [
        ("1~3 张图", "1 行横排", (1, 3), "#2563EB"),
        ("4 张图", "2 x 2 田字格", (2, 2), "#0284C7"),
        ("5~6 张图", "3 列 x 2 行", (2, 3), "#0D9488"),
        ("7~9 张图", "3 列 x 3 行", (3, 3), "#7C3AED"),
    ]
    cw, ch = 330, 220
    for idx, (lbl, mode, (rows, cols), col_hex) in enumerate(cards):
        x0 = 30 + idx * (cw + 40)
        y0 = 64
        draw.rounded_rectangle([x0, y0, x0 + cw, y0 + ch], radius=12, fill="#F8FAFC", outline=col_hex, width=3)
        draw.text((x0 + 18, y0 + 12), f"{lbl}：{mode}", fill=col_hex, font=f_sub)

        gx, gy = x0 + 24, y0 + 54
        gw, gh = cw - 48, ch - 74
        cell_w = (gw - (cols - 1) * 8) // cols
        cell_h = (gh - (rows - 1) * 8) // rows
        num = 1
        for r in range(rows):
            for c in range(cols):
                cx0 = gx + c * (cell_w + 8)
                cy0 = gy + r * (cell_h + 8)
                draw.rectangle([cx0, cy0, cx0 + cell_w, cy0 + cell_h], fill="#DBEAFE", outline="#60A5FA", width=2)
                draw.text((cx0 + cell_w // 2 - 10, cy0 + cell_h // 2 - 10), f"图{num}", fill="#1E3A5F", font=f_small)
                num += 1

    img.save(out_path, "PNG")
    return out_path


# ================= 3. PDF 组件构建 =================
def _styles():
    base = getSampleStyleSheet()
    return {
        "title": ParagraphStyle(
            "ManualTitle",
            parent=base["Title"],
            fontName="YaHeiBold",
            fontSize=22,
            leading=28,
            textColor=colors.white,
            alignment=TA_CENTER,
        ),
        "subtitle": ParagraphStyle(
            "ManualSubtitle",
            parent=base["Normal"],
            fontName="YaHei",
            fontSize=10.5,
            leading=15,
            textColor=colors.HexColor("#E2E8F0"),
            alignment=TA_CENTER,
        ),
        "h1": ParagraphStyle(
            "H1",
            parent=base["Heading1"],
            fontName="YaHeiBold",
            fontSize=13.5,
            leading=19,
            textColor=NAVY,
            spaceBefore=6,
            spaceAfter=4,
        ),
        "body": ParagraphStyle(
            "Body",
            parent=base["Normal"],
            fontName="YaHei",
            fontSize=9.5,
            leading=14.5,
            textColor=DARK_TEXT,
            wordWrap="CJK",
        ),
        "sop_head": ParagraphStyle(
            "SopHead",
            parent=base["Normal"],
            fontName="YaHeiBold",
            fontSize=10,
            leading=14,
            textColor=NAVY,
            wordWrap="CJK",
        ),
        "sop_cell": ParagraphStyle(
            "SopCell",
            parent=base["Normal"],
            fontName="YaHei",
            fontSize=9,
            leading=14.2,
            textColor=DARK_TEXT,
            wordWrap="CJK",
        ),
        "caption": ParagraphStyle(
            "Caption",
            parent=base["Normal"],
            fontName="YaHei",
            fontSize=8.5,
            leading=12,
            textColor=GRAY_TEXT,
            alignment=TA_CENTER,
            wordWrap="CJK",
        ),
    }


def _sop_card(st, sop_id, title, need_do, how_to, do_not):
    """生成标准化三栏 SOP 卡片：需要做什么 / 怎么做 / 不能做什么"""
    header = Paragraph(f"<b>{sop_id}｜{title}</b>", ParagraphStyle(
        "CardTitle", fontName="YaHeiBold", fontSize=11, leading=15, textColor=colors.white
    ))
    rows = [
        [header, ""],
        [
            Paragraph("<b>需要做什么</b>", ParagraphStyle("L1", fontName="YaHeiBold", fontSize=9.5, leading=13, textColor=BLUE)),
            Paragraph(need_do, st["sop_cell"]),
        ],
        [
            Paragraph("<b>怎么做</b>", ParagraphStyle("L2", fontName="YaHeiBold", fontSize=9.5, leading=13, textColor=GREEN)),
            Paragraph(how_to, st["sop_cell"]),
        ],
        [
            Paragraph("<b>不能做什么</b>", ParagraphStyle("L3", fontName="YaHeiBold", fontSize=9.5, leading=13, textColor=RED)),
            Paragraph(do_not, st["sop_cell"]),
        ],
    ]
    tbl = Table(rows, colWidths=[26 * mm, 148 * mm])
    tbl.setStyle(TableStyle([
        ("SPAN", (0, 0), (1, 0)),
        ("BACKGROUND", (0, 0), (1, 0), NAVY),
        ("BACKGROUND", (0, 1), (0, 1), LIGHT_BLUE),
        ("BACKGROUND", (1, 1), (1, 1), colors.white),
        ("BACKGROUND", (0, 2), (0, 2), LIGHT_GREEN),
        ("BACKGROUND", (1, 2), (1, 2), colors.white),
        ("BACKGROUND", (0, 3), (0, 3), LIGHT_RED),
        ("BACKGROUND", (1, 3), (1, 3), colors.HexColor("#FFFBFB")),
        ("BOX", (0, 0), (-1, -1), 0.9, NAVY),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, BORDER_GRAY),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
    ]))
    return tbl


def _add_screenshot(story, st, screenshots_dir, filename, caption, max_w_mm=174, max_h_mm=108):
    if not screenshots_dir:
        return
    fpath = os.path.join(screenshots_dir, filename)
    if not os.path.exists(fpath):
        return
    with PILImage.open(fpath) as im:
        pw, ph = im.size
    ratio = min((max_w_mm * mm) / pw, (max_h_mm * mm) / ph)
    w, h = pw * ratio, ph * ratio
    img_flow = Image(fpath, width=w, height=h)
    box = Table([[img_flow], [Paragraph(caption, st["caption"])]], colWidths=[max_w_mm * mm])
    box.setStyle(TableStyle([
        ("BOX", (0, 0), (0, 0), 0.6, BORDER_GRAY),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    story.append(Spacer(1, 3 * mm))
    story.append(box)


def _page_footer(canvas, doc):
    canvas.saveState()
    canvas.setFont("YaHei", 8)
    canvas.setFillColor(GRAY_TEXT)
    canvas.drawString(18 * mm, 10 * mm, "皮肤病理报告系统 v8.1｜标准操作手册 (SOP)")
    canvas.drawRightString(A4[0] - 18 * mm, 10 * mm, f"第 {doc.page} 页")
    canvas.restoreState()


def build_manual_pdf(pdf_path, screenshots_dir=None):
    work_dir = os.path.dirname(os.path.abspath(pdf_path))
    img_dir = os.path.join(work_dir, ".temp_imgs")
    os.makedirs(img_dir, exist_ok=True)

    diag_workflow = create_workflow_diagram(os.path.join(img_dir, "diag_sop_workflow.png"))
    diag_layout = create_layout_diagram(os.path.join(img_dir, "diag_sop_layout.png"))

    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=A4,
        leftMargin=18 * mm,
        rightMargin=18 * mm,
        topMargin=14 * mm,
        bottomMargin=16 * mm,
        title="皮肤病理报告系统 快速入门操作手册 (SOP v8.1)",
    )
    st = _styles()
    story = []

    # -------- 第 1 页：极简封面条 + 全流程总览 + SOP-01 --------
    banner = Table(
        [
            [Paragraph("皮肤病理报告系统 · 快速入门操作手册", st["title"])],
            [Paragraph("版本：v8.1 标准操作指南 (SOP)｜极简上手·一看就会·直接照做", st["subtitle"])],
        ],
        colWidths=[174 * mm],
    )
    banner.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), NAVY),
        ("TOPPADDING", (0, 0), (0, 0), 10),
        ("BOTTOMPADDING", (0, 1), (0, 1), 10),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
    ]))
    story.append(banner)
    story.append(Spacer(1, 4 * mm))

    story.append(Paragraph("本手册只讲三件事：<b>需要做什么</b>、<b>怎么做</b>、<b>不能做什么</b>。日常操作按下方 1→6 顺序执行即可。", st["body"]))
    story.append(Spacer(1, 3 * mm))
    story.append(Image(diag_workflow, width=174 * mm, height=39 * mm))
    story.append(Spacer(1, 4 * mm))

    story.append(_sop_card(
        st,
        "SOP-01",
        "日常开机启动、配置切换、日志与安全退出",
        need_do="桌面仅保留一个图标启动或回到系统页面；支持快速切回历史工作目录/医生配置，异常时一键打印调试日志，下班安全彻底关机。",
        how_to=(
            "<b>1. 首次/再次进入：</b>直接双击桌面快捷方式「<b>启动系统(无黑框后台版).vbs</b>」，浏览器会自动弹出工作台；关掉网页再进也只点这同一个图标。<br/>"
            "<b>2. 既往设置快速切换：</b>在「<b>系统设置</b>」中，工作目录、报告医生与审核医生下方均提供历史下拉框，点击即可填回既往确认过的设置，点保存立即生效。<br/>"
            "<b>3. 排查与彻底退出：</b>日常不额外生成日志文件；如需反馈问题请在系统设置点【<b>打印日志</b>】获取 <code>log\\</code> 文件；下班点设置右下角红色【<b>彻底退出程序</b>】（先确认已保存全部更改）或运行目录内的「<b>停止系统.bat</b>」。"
        ),
        do_not=(
            "• <b>不要</b>把软件文件夹里的单独程序拖到桌面（请在「启动系统(无黑框后台版).vbs」上右键→发送到→桌面快捷方式）。<br/>"
            "• <b>不要</b>在还有报告或资料未保存时点击【彻底退出程序】确认框——退出前先回对应页签点保存。<br/>"
            "• <b>不要</b>在首次配置向导时跳过工作目录设置，首次选好「工作目录」即可长期自动记住。"
        ),
    ))

    story.append(Spacer(1, 4 * mm))
    # 编号前缀速查小表
    prefix_tbl = Table(
        [
            [Paragraph("<b>病理编号前缀速查（登记时按报告分类点选）</b>", ParagraphStyle("PH", fontName="YaHeiBold", fontSize=9.5, textColor=colors.white)), "", "", "", ""],
            ["无前缀", "B 前缀", "L 前缀", "H 前缀", "T 前缀"],
            ["普通门诊报告", "病房报告", "分院区门诊报告", "会诊报告", "其他特殊报告"],
        ],
        colWidths=[34.8 * mm] * 5,
    )
    prefix_tbl.setStyle(TableStyle([
        ("SPAN", (0, 0), (4, 0)),
        ("BACKGROUND", (0, 0), (4, 0), BLUE),
        ("BACKGROUND", (0, 1), (4, 1), LIGHT_BLUE),
        ("FONTNAME", (0, 1), (-1, -1), "YaHei"),
        ("FONTNAME", (0, 1), (4, 1), "YaHeiBold"),
        ("FONTSIZE", (0, 1), (-1, -1), 8.5),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOX", (0, 0), (-1, -1), 0.7, BLUE),
        ("INNERGRID", (0, 0), (-1, -1), 0.4, BORDER_GRAY),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(prefix_tbl)

    story.append(Spacer(1, 3.5 * mm))
    find_alert = Table(
        [[Paragraph(
            "<b>⚠ 重要提示｜在各模块患者列表找不到想找的患者怎么办？</b><br/>"
            "<b>1. 首先排查【筛选选项】是否正确：</b>「报告审核」默认只显示<b>待审核与待重切</b>，「免疫组化」默认只显示<b>未创建免疫组化报告</b>，「报告输出」默认隐藏<b>需重新归档</b>；找不到已保存/已归档/已创建患者时请先切换筛选下拉框。<br/>"
            "<b>2. 其次排查【日期选择】：</b>「患者信息录入」「报告制作」「报告输出」默认只显示<b>今日</b>，查往日病例请点击【全部】或调整报告/送检日期。",
            ParagraphStyle("FindAlert", fontName="YaHei", fontSize=8.8, leading=13.5, textColor=RED, wordWrap="CJK"),
        )]],
        colWidths=[174 * mm],
    )
    find_alert.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT_RED),
        ("BOX", (0, 0), (-1, -1), 1.1, RED),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 9),
        ("RIGHTPADDING", (0, 0), (-1, -1), 9),
    ]))
    story.append(find_alert)

    # -------- 第 2 页：SOP-02 患者录入 + 实景截图 1 --------
    story.append(PageBreak())
    story.append(_sop_card(
        st,
        "SOP-02",
        "登记新患者与创建病理照片文件夹（示例：张建国）",
        need_do="为每位新患者生成不重复的当日病理号、Word 报告初稿，以及存放显微照片的专属文件夹。",
        how_to=(
            "<b>① 编号：</b>选好来源前缀（无 / B / L / H / T），点击【<b>自动编号</b>】。<br/>"
            "<b>② 填表：</b>输入患者姓名（如：张建国）、性别、年龄（新生儿可填 3月 / 15天），点击图片数 <b>1~9</b> 并补全每张图对应的送检部位。<br/>"
            "<b>③ 建档：</b>点绿色的【<b>保存并生成病理报告</b>】，右侧“今日列表”会立刻出现该患者，同时硬盘里自动建好照片文件夹。<br/>"
            "<b>④ 对照：</b>选中右侧列表中的患者后点【<b>临床照片查询</b>】，可一键查看关联的皮肤科临床皮损照片。"
        ),
        do_not=(
            "• <b>不要</b>自己硬编和别人一样的病理号——系统会提示重号并拦截。<br/>"
            "• <b>不要</b>在外部用 Word 手动改病理号或改“临床照片”文件夹名；如需改病理号请回网页「修改患者信息」改，改名后若遇弹窗按需确认立即重归档即可。<br/>"
            "• <b>不要</b>选了 4 张图却只填 2 个送检部位，部位框要和图片张数保持一致。"
        ),
    ))
    _add_screenshot(story, st, screenshots_dir, "shot1_entry.png", "附图 1：患者录入界面按钮引导（①自动编号 → ②填表选图数 → ③保存建档 → ④临床对照）", max_h_mm=128)

    # -------- 第 3 页：SOP-03 报告制作 + 实景截图 2 --------
    story.append(PageBreak())
    story.append(_sop_card(
        st,
        "SOP-03",
        "状态筛选、放显微照片与「今日/全量未归档一键归档」",
        need_do="用双维度筛选快速找到待制作或需重归档报告，放好显微图与词条模板，确认后单人或批量归档。",
        how_to=(
            "<b>① 批量归档与双筛选：</b>右侧支持「进度 × 标记」双筛选；下班收尾点【<b>一键归档今日已保存未归档报告</b>】，"
            "或点下方【<b>一键归档所有未归档的报告</b>】确认后批量归档跨日未归档/已审核未归档/需重归档病例。<br/>"
            "<b>② 放图核对：</b>先点蓝色【<b>打开/复制路径</b>】把显微图片放入文件夹（点【<b>临床照片查询</b>】可对照皮损）。<br/>"
            "<b>③ 选图写诊断：</b>选好照片排版、套用常用词条模板（按需勾选待审核/需重切/仅免疫组化），点【<b>保存报告并输出</b>】。<br/>"
            "<b>④ 归档/打一页：</b>点完保存可直接点【<b>一键归档</b>】（卡顿时系统会自动排队等待保存落盘后再归档，绝不误归空白初稿）；需核对单可点右侧【<b>打印第一页</b>】。"
        ),
        do_not=(
            "• <b>不要</b>修改内容后不点保存就直接点归档——系统会弹窗严格拦截并提示先点击【保存报告并输出】。<br/>"
            "• <b>不要</b>在文件夹里手工重命名「病理报告输出」内的报告文件名，若曾手工改名请先回网页重新保存或在综合查询中同步。<br/>"
            "• <b>不要</b>开着电脑版 Word 占用同一份报告，同时又在网页里点保存/归档；外部改完请先关闭 Word 再回网页，出现「Word已外改」时点【<b>确定</b>】即可保留样式批注导入。<br/>"
            "• <b>不要</b>把还勾着“待审核 / 需重切”的疑难病例强行直接归档，须经报告审核完成审核后再归档。"
        ),
    ))
    _add_screenshot(story, st, screenshots_dir, "shot2_making.png", "附图 2：报告制作工作区（①双维度筛选与今日/全量批量归档 → ②放图核对 → ③保存输出 → ④一键归档/打印）", max_h_mm=114)

    # -------- 第 4 页：SOP-04 报告审核 + 实景截图 3 --------
    story.append(PageBreak())
    story.append(_sop_card(
        st,
        "SOP-04",
        "报告审核筛选、重切补图与审后自动归档",
        need_do="筛选处理待审核/待重切病例（默认展示待审核与待重切），放好重切图并审核放行，按需立即自动归档或暂存重归档。",
        how_to=(
            "<b>① 筛选与放重切图：</b>进入「报告审核」默认显示「<b>待审核与待重切</b>」（报告/送检日期默认全部），可切换「待审核患者 / 待重切患者 / 已审核未归档 / 已审核已归档 / 全部」；放入重切图后点【<b>重新读取照片</b>】。<br/>"
            "<b>② 改稿同步：</b>修改医生/日期/诊断后点【<b>保存修改并同步草稿</b>】（不直改已归档正式库，自动维护双草稿一致）。<br/>"
            "<b>③ 边存边打：</b>需要打纸质第 1 页核对单请医生/主任（如李主任）签核时，点【<b>一键打印第一页</b>】。<br/>"
            "<b>④ 审核自动归档：</b>点绿色【<b>完成审核</b>】会同步清除待审核/待重切并弹窗询问：点<b>确定（是）</b>立即自动归档，点<b>取消（否）</b>标为需重新归档。"
        ),
        do_not=(
            "• <b>不要</b>在电脑文件夹窗口里手动 Delete 删掉待审核或重切患者目录，任何退回/作废均走网页按钮。<br/>"
            "• <b>不要</b>忘记若审核弹窗点了“取消（否）”暂不归档，事后可回「报告制作」用一键归档补归档。<br/>"
            "• <b>不要</b>在外部 Word 未保存关闭时点击网页归档移动文件，外改润色后先关闭 Word 再回网页保存/归档。"
        ),
    ))
    _add_screenshot(story, st, screenshots_dir, "shot3_review.png", "附图 3：报告审核工作区（①待审与重切/已审筛选与拍照路径 → ②保存同步草稿 → ③打印首页 → ④完成审核自动归档）", max_h_mm=124)

    # -------- 第 5 页：SOP-05 独立免疫组化 + 实景截图 4 --------
    story.append(PageBreak())
    story.append(_sop_card(
        st,
        "SOP-05",
        "免疫组化状态筛选与第二份独立报告制作",
        need_do="按创建/保存/归档筛选免疫组化患者（默认显示未创建免疫组化报告），在不改动常规原件前提下生成「*_免疫组化报告」。",
        how_to=(
            "<b>① 筛选与建副本：</b>切到「免疫组化」页签（默认只显示<b>未创建免疫组化报告</b>，若找已建/已存/已归档请切换左上筛选框），选中原报告已归档患者点【<b>创建/重建组化报告</b>】。<br/>"
            "<b>② 放染色照片：</b>点【<b>打开/复制照片路径</b>】放入免疫组化显微图，可同时点【<b>临床照片查询</b>】对照。<br/>"
            "<b>③ 独立存与归档：</b>录入染色结果后<b>必须先点【保存】</b>（状态转为已保存未归档），随后可直接点【<b>归档</b>】（刚点保存系统会自动衔接等待保存落盘再归档），输出独立「*_免疫组化报告」。<br/>"
            "<b>④ 误标作废：</b>如不再加做或建错，点红色【<b>删除免疫组化报告</b>】安全清理，绝不损伤原常规报告。"
        ),
        do_not=(
            "• <b>不要</b>刚创建免疫组化报告尚未点击【保存】就直接点【归档】——系统会统一弹窗拦截，须先保存成品草稿后再归档。<br/>"
            "• <b>不要</b>直接去修改已归档的原常规病理 Word 冒充免疫组化报告，也不要手改组化草稿或「*_免疫组化报告」文件名后缀。<br/>"
            "• <b>不要</b>混淆删除按钮：此处的删除仅清组化第二份报告，不会删除常规原报告。"
        ),
    ))
    _add_screenshot(story, st, screenshots_dir, "shot4_ihc.png", "附图 4：独立免疫组化工作区（左上默认筛未创建 + ①建工作副本 → ②放染色照片 → ③保存并归档 → ④安全删除）", max_h_mm=118)

    # -------- 第 6 页：SOP-06 报告输出、签名单与综合查询 + 实景截图 5 --------
    story.append(PageBreak())
    story.append(_sop_card(
        st,
        "SOP-06",
        "报告三栏精准筛选、列表批量打印、领取签名单与综合查询",
        need_do="按报告日/完成审核日/组化生成日精确筛选三栏已归档报告并批量打印当前列表，导出签名单；在综合查询按病理诊断及四维全态筛选，并一键刷新定位具体外改 Word 目录。",
        how_to=(
            "<b>①②③ 三栏列表一键打印：</b>「报告输出」默认显示<b>报告日期=今日</b>且正式已归档的报告（按需勾选「显示需重新归档报告」），点各栏【<b>一键打印列表中的所有报告</b>】按当前筛选条件批量打印第 1 页。<br/>"
            "<b>④ 多维度日期过滤：</b>中栏支持<b>完成审核日期</b>（今日/本周/全部），右栏支持<b>组化生成日期</b>（与编辑页修改的报告日期独立）。<br/>"
            "<b>⑤ 导签名单：</b>切到顶部「<b>报告签名单</b>」页签，一键生成 Word 版和 Excel 版患者报告领取签名单。<br/>"
            "<b>⑥ 查历史、病理诊断检索与四维全态筛选：</b>切到「<b>病历综合查询</b>」（默认展示全部患者），支持独立【<b>病理诊断</b>】检索框及「<b>报告进度 × 审核流转 × 免疫组化 × 外部Word</b>」四维正交组合筛选；点右上【<b>刷新列表</b>】重检外部 Word 修改，点高亮【<b>目录</b>】可黄标定位具体外改文件夹，调整状态点【<b>修改状态</b>】。"
        ),
        do_not=(
            "• <b>不要</b>在待打印列表存在「Word已外改」、网页未保存修改或输出文件被删除/手改名时强行打印——三栏均严格读取对应输出草稿，发现异常将自动中止打印并弹窗提示先同步或重新保存。<br/>"
            "• <b>不要</b>混淆组化列表的「组化生成日期（创建副本时间）」与组化界面手动修改的「报告日期（Word 内日期）」。<br/>"
            "• <b>不要</b>连续狂点【批量打印】，也不要手拖 Word 底部签名栏前的空格。"
        ),
    ))
    _add_screenshot(story, st, screenshots_dir, "shot5_output.png", "附图 5：报告输出三列表（默认今日已归档，新增完成审核日/组化生成日、重归档开关与列表全打印）", max_h_mm=104)

    # -------- 第 7 页：1-9 图排版图 + 常见问题 10 秒自查表 --------
    story.append(PageBreak())
    story.append(Paragraph("附表 1：图文自动排版规则（1~9 张图均无需手工调格）", st["h1"]))
    story.append(Image(diag_layout, width=174 * mm, height=37 * mm))
    story.append(Spacer(1, 5 * mm))

    story.append(Paragraph("附表 2：常见操作问题 10 秒自查表", st["h1"]))
    faq_rows = [
        [
            Paragraph("<b>遇到什么情况</b>", ParagraphStyle("FH", fontName="YaHeiBold", fontSize=9.5, textColor=colors.white)),
            Paragraph("<b>原因说明（极简版）</b>", ParagraphStyle("FH", fontName="YaHeiBold", fontSize=9.5, textColor=colors.white)),
            Paragraph("<b>立刻怎么做</b>", ParagraphStyle("FH", fontName="YaHeiBold", fontSize=9.5, textColor=colors.white)),
        ],
        [
            "在某模块左侧患者列表里找不到想找的患者",
            "该模块默认带有状态筛选或只看今日，把目标患者过滤掉了",
            "<b>1. 先排查筛选选项</b>（审核默认仅看待审核与待重切、组化默认仅看未创建）；<b>2. 再排查日期选择</b>（制作/输出默认今日，可点【全部】）",
        ],
        [
            "关掉浏览器后想再进系统，双击图标没反应或怕多开",
            "后台服务本来就还开着，不会多开新窗口",
            "直接再双击一次桌面「启动系统(无黑框后台版).vbs」，网页会自动弹出来",
        ],
        [
            "患者列表显示黄标「Word已外改」或保存被拦截",
            "有人直接用电脑 Word 改过并保存了这份文件",
            "在「病历综合查询」点【刷新列表】可即时重检，点高亮的【目录】按钮可看到黄色标出的具体外改文件夹；点患者按提示点【确定】即可导入修改",
        ],
        [
            "点归档提示“未保存改动”或“未找到成品输出报告（若曾手工重命名...）”",
            "页面有未保存改动、尚未保存成品草稿，或在文件夹手工改过输出文件名",
            "先点【<b>保存报告并输出</b>】（免疫组化点【保存】）后再归档；若曾手工改名输出文件，请先重新保存或在「病历综合查询」中同步",
        ],
        [
            "点生成或归档提示“文件被占用 / 无法保存”",
            "您用电脑版 Word 打开了这份报告还没关",
            "把任务栏里对应的 Word 窗口保存并关闭，回网页再点一次按钮即可",
        ],
        [
            "删除或覆盖时弹出“回收站移入失败—防永久删除拦截”",
            "工作目录处于网络共享盘或权限受限，无法进回收站",
            "不建议直接永久删除，请核对无误后再确认；日常旧版本报告会自动先存一份到系统回收站",
        ],
        [
            "想给某位患者补改几天前已经归档的报告",
            "报告已进入历史归档库",
            "去「病历综合查询」搜姓名/病理号/日期找到他，点编辑或撤销归档后再修改",
        ],
        [
            "打印出来的报告最后签名跑到了第 2 页",
            "文字行数偏多或手改了多余空行",
            "删掉报告里自己多敲的空行后在网页点保存重生成（勿手拉空格）",
        ],
        [
            "点打印没反应或报错（尤其旧系统/老 Word）",
            "默认打印机未设好，或正在弹窗确认",
            "进控制面板确认默认打印机在线有纸；使用软件前确保 Word 未卡在弹窗状态",
        ],
        [
            "软件异常需要排查或想彻底重启刷新",
            "需要导出运行调试信息或冷重启后台服务",
            "进「系统设置」点【打印日志】获取调试文件；点右下角【彻底退出程序】或双击目录内「停止系统.bat」后重新点「.vbs」启动",
        ],
    ]
    p_rows = []
    for i, r in enumerate(faq_rows):
        if i == 0:
            p_rows.append(r)
        else:
            p_rows.append([Paragraph(c, st["sop_cell"]) for c in r])

    faq_tbl = Table(p_rows, colWidths=[50 * mm, 52 * mm, 72 * mm])
    faq_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, ROW_ALT]),
        ("BOX", (0, 0), (-1, -1), 0.8, NAVY),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, BORDER_GRAY),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(faq_tbl)

    story.append(Spacer(1, 3.5 * mm))
    tip_box = Table(
        [[Paragraph(
            "<b>日常口诀（贴在工位旁）：</b><br/>"
            "上班双击 .vbs 一图标直接进 → 编号建档放照片 → 选词条预览没问题就归档 → "
            "需重切进「报告审核」→ 加做组化走独立页签 → 批量打印配签名单 → 下班点退出或「停止系统.bat」。",
            ParagraphStyle("Tip", fontName="YaHei", fontSize=9.5, leading=14.5, textColor=NAVY, wordWrap="CJK"),
        )]],
        colWidths=[174 * mm],
    )
    tip_box.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT_AMBER),
        ("BOX", (0, 0), (-1, -1), 0.9, AMBER),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
    ]))
    story.append(tip_box)

    doc.build(story, onFirstPage=_page_footer, onLaterPages=_page_footer)
    # 清理临时示意图
    for f in (diag_workflow, diag_layout):
        if os.path.exists(f):
            try:
                os.remove(f)
            except OSError:
                pass
    try:
        os.rmdir(img_dir)
    except OSError:
        pass


def main():
    parser = argparse.ArgumentParser(description="生成皮肤病理报告系统快速入门操作手册 PDF")
    parser.add_argument(
        "--output",
        default=os.path.join(
            os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
            "文档",
            "皮肤病理报告系统_快速入门操作手册.pdf",
        ),
        help="输出 PDF 路径",
    )
    parser.add_argument(
        "--screenshots-dir",
        default=None,
        help="可选：脱敏标注截图所在目录（包含 shot1_entry.png ~ shot5_output.png）",
    )
    args = parser.parse_args()
    build_manual_pdf(args.output, screenshots_dir=args.screenshots_dir)
    print(f"[OK] Generated SOP Manual PDF: {args.output}")


if __name__ == "__main__":
    main()
