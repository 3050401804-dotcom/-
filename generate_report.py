# -*- coding: utf-8 -*-
"""生成机械臂具身智能综合实验课程设计报告 — 格式规范版"""

import os
from PIL import Image
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement

BASE_DIR = r"D:\body_intelligence\mechanical_arm\lerobot-mujoco-tutorial-master"
MEDIA_DIR = os.path.join(BASE_DIR, "media")
SNAPSHOT_DIR = os.path.join(MEDIA_DIR, "_snapshots")
OUTPUT_PATH = os.path.join(BASE_DIR, "机械臂具身智能综合实验报告.docx")

# ── GIF → 静态 PNG 转换 ──
def gif_to_png_snapshots():
    """将 media 下所有 GIF 的第一帧转为 PNG，存入 _snapshots/"""
    os.makedirs(SNAPSHOT_DIR, exist_ok=True)
    for fname in os.listdir(MEDIA_DIR):
        if fname.lower().endswith('.gif'):
            gif_path = os.path.join(MEDIA_DIR, fname)
            png_name = os.path.splitext(fname)[0] + '.png'
            png_path = os.path.join(SNAPSHOT_DIR, png_name)
            if os.path.exists(png_path):
                continue  # 已转换过，跳过
            try:
                img = Image.open(gif_path)
                img.seek(0)
                img = img.convert('RGB')
                img.save(png_path, 'PNG')
                print(f'  OK {fname} -> {png_name}  ({os.path.getsize(png_path)//1024} KB)')
            except Exception as e:
                print(f'  FAIL {fname}: {e}')

# 执行转换
print('Converting GIFs to static PNG snapshots...')
gif_to_png_snapshots()

# ── 字号常量 ──
SIZE_H1   = Pt(16)   # 三号
SIZE_H2   = Pt(15)   # 小三号
SIZE_H3   = Pt(14)   # 四号
SIZE_BODY = Pt(12)   # 小四号
SIZE_TOC  = Pt(14)   # 四号
SIZE_CAP  = Pt(10.5) # 五号


# ═══════════════════════════════════════════════════
# 辅助函数
# ═══════════════════════════════════════════════════

def _set_font(run, latin='Times New Roman', ea='宋体', size=SIZE_BODY, bold=False):
    """统一设置西文/中日韩字体、字号、加粗"""
    run.font.size = size
    run.bold = bold
    run.font.name = latin
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), ea)
    rFonts.set(qn('w:ascii'), latin)
    rFonts.set(qn('w:hAnsi'), latin)
    rFonts.set(qn('w:cs'), latin)


def _add_paragraph(doc, text, size=SIZE_BODY, latin='Times New Roman', ea='宋体',
                   bold=False, alignment=None, first_line_indent=True,
                   line_spacing=1.5, space_before=0, space_after=Pt(2)):
    """添加正文段落"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = line_spacing
    pf.space_before = Pt(space_before)
    pf.space_after = space_after
    if first_line_indent:
        pf.first_line_indent = Cm(0.74)  # 两字符缩进
    if alignment is not None:
        p.alignment = alignment
    run = p.add_run(text)
    _set_font(run, latin=latin, ea=ea, size=size, bold=bold)
    return p


def _add_heading_custom(doc, text, level, number_str):
    """
    添加带编号的标题（黑体），使用 Word 内置 Heading 样式以便 TOC 识别。
    level: 1/2/3
    number_str: 如 "1"、"1.1"、"1.1.1"
    """
    size_map = {1: SIZE_H1, 2: SIZE_H2, 3: SIZE_H3}
    style_map = {1: 'Heading 1', 2: 'Heading 2', 3: 'Heading 3'}

    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(12 if level == 1 else 6)
    pf.space_after = Pt(6 if level == 1 else 3)

    # 应用 Word 内置样式 (TOC 依赖此样式识别)
    p.style = doc.styles[style_map[level]]

    full_text = f'{number_str}  {text}'
    run = p.add_run(full_text)
    _set_font(run, latin='黑体', ea='黑体', size=size_map[level], bold=True)

    # 清除样式自带的字体设置，确保黑体生效
    _clear_style_font_overrides(p, number_str, text, level, size_map)
    return p


def _clear_style_font_overrides(p, number_str, text, level, size_map):
    """清除段落样式可能覆盖的字体设置，确保黑体 + 正确字号"""
    size = size_map[level]
    full_text = f'{number_str}  {text}'
    for run in p.runs:
        run.font.size = size
        run.bold = True
        run.font.name = '黑体'
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:eastAsia'), '黑体')
        rFonts.set(qn('w:ascii'), '黑体')
        rFonts.set(qn('w:hAnsi'), '黑体')
        rFonts.set(qn('w:cs'), '黑体')


def _add_figure_caption(doc, text):
    """图题注：宋体五号，居中"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(3)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.2
    run = p.add_run(text)
    _set_font(run, latin='Times New Roman', ea='宋体', size=SIZE_CAP, bold=False)
    return p


def _add_table_caption(doc, text):
    """表题注：宋体五号，居中"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(6)
    pf.space_after = Pt(3)
    pf.line_spacing = 1.2
    run = p.add_run(text)
    _set_font(run, latin='Times New Roman', ea='宋体', size=SIZE_CAP, bold=False)
    return p


def _add_img(doc, filename, width_inches=4.5):
    """安全插图。优先用 _snapshots/ 下的 PNG（GIF 已转），其次用原始文件，PNG 直接使用。"""
    name, ext = os.path.splitext(filename)

    # GIF → 先用转换后的 PNG
    if ext.lower() == '.gif':
        snapshot_path = os.path.join(SNAPSHOT_DIR, name + '.png')
        if os.path.exists(snapshot_path):
            doc.add_picture(snapshot_path, width=Inches(width_inches))
            doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            return True
        # 回退：尝试原始 GIF
        img_path = os.path.join(MEDIA_DIR, filename)
        if os.path.exists(img_path):
            doc.add_picture(img_path, width=Inches(width_inches))
            doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            return True

    # PNG / 其他：直接用原文件
    img_path = os.path.join(MEDIA_DIR, filename)
    if os.path.exists(img_path):
        doc.add_picture(img_path, width=Inches(width_inches))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        return True

    # 不存在
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f'[ 图片缺失: {filename} ]')
    _set_font(run, size=Pt(9))
    run.font.color.rgb = RGBColor(150, 150, 150)
    return False


def _make_table(doc, headers, data, col_widths=None):
    """
    创建规范表格：
    - 表头加粗居中
    - 数据单元格 宋体五号 居中
    - 浅色网格样式
    """
    table = doc.add_table(rows=1 + len(data), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # ── 表头 ──
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(h)
        _set_font(run, latin='Times New Roman', ea='宋体', size=Pt(10), bold=True)
        # 灰色底色
        shading = OxmlElement('w:shd')
        shading.set(qn('w:fill'), 'D9E2F3')
        shading.set(qn('w:val'), 'clear')
        cell._tc.get_or_add_tcPr().append(shading)

    # ── 数据 ──
    for r, row_data in enumerate(data):
        for c, val in enumerate(row_data):
            cell = table.rows[r + 1].cells[c]
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(str(val))
            _set_font(run, latin='Times New Roman', ea='宋体', size=Pt(10))

    # ── 边框 ──
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement('w:tblPr')
    borders = OxmlElement('w:tblBorders')
    for edge in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        element = OxmlElement(f'w:{edge}')
        element.set(qn('w:val'), 'single')
        element.set(qn('w:sz'), '4')
        element.set(qn('w:space'), '0')
        element.set(qn('w:color'), '808080')
        borders.append(element)
    tblPr.append(borders)

    # ── 列宽（如果指定） ──
    if col_widths:
        for row in table.rows:
            for i, w in enumerate(col_widths):
                row.cells[i].width = Cm(w)

    return table


def _insert_toc(doc):
    """插入自动目录域代码，Word 打开后右键更新即可"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    run = p.add_run()
    fldChar_begin = OxmlElement('w:fldChar')
    fldChar_begin.set(qn('w:fldCharType'), 'begin')
    run._r.append(fldChar_begin)

    run2 = p.add_run()
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = ' TOC \\o "1-3" \\h \\z \\u '
    run2._r.append(instrText)

    run3 = p.add_run()
    fldChar_separate = OxmlElement('w:fldChar')
    fldChar_separate.set(qn('w:fldCharType'), 'separate')
    run3._r.append(fldChar_separate)

    run4 = p.add_run('（请在 Word 中右键此处 → 更新域，生成目录）')
    _set_font(run4, latin='Times New Roman', ea='宋体', size=SIZE_TOC)

    run5 = p.add_run()
    fldChar_end = OxmlElement('w:fldChar')
    fldChar_end.set(qn('w:fldCharType'), 'end')
    run5._r.append(fldChar_end)


def _add_page_number_footer(doc):
    """添加页脚居中页码"""
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # PAGE 域代码
        run1 = p.add_run()
        fldChar_begin = OxmlElement('w:fldChar')
        fldChar_begin.set(qn('w:fldCharType'), 'begin')
        run1._r.append(fldChar_begin)

        run2 = p.add_run()
        instrText = OxmlElement('w:instrText')
        instrText.set(qn('xml:space'), 'preserve')
        instrText.text = ' PAGE '
        run2._r.append(instrText)

        run3 = p.add_run()
        fldChar_separate = OxmlElement('w:fldChar')
        fldChar_separate.set(qn('w:fldCharType'), 'separate')
        run3._r.append(fldChar_separate)

        run4 = p.add_run('1')
        _set_font(run4, size=Pt(10))

        run5 = p.add_run()
        fldChar_end = OxmlElement('w:fldChar')
        fldChar_end.set(qn('w:fldCharType'), 'end')
        run5._r.append(fldChar_end)


def _setup_styles(doc):
    """全局样式初始化：修改 Heading 1/2/3 使其不含多余间距"""
    for lvl, size in [(1, SIZE_H1), (2, SIZE_H2), (3, SIZE_H3)]:
        style_name = f'Heading {lvl}'
        style = doc.styles[style_name]
        style.font.size = size
        style.font.bold = True
        style.font.name = '黑体'
        pf = style.paragraph_format
        pf.line_spacing = 1.5
        style.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')


# ═══════════════════════════════════════════════════
# 主函数
# ═══════════════════════════════════════════════════

def create_report():
    doc = Document()

    # ────── 页面设置 ──────
    for section in doc.sections:
        section.top_margin    = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin   = Cm(3.0)
        section.right_margin  = Cm(2.5)
        # 无页眉
        section.header_distance = Cm(0)
        section.different_first_page_header_footer = False

    # 全局样式
    _setup_styles(doc)

    # ────── 封面 ──────
    for _ in range(7):
        doc.add_paragraph()

    # 标题
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('基于模仿学习的机械臂具身智能综合实验')
    _set_font(run, latin='黑体', ea='黑体', size=Pt(26), bold=True)
    run.font.color.rgb = RGBColor(0, 51, 102)

    # 副标题
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('—— 课程设计报告 ——')
    _set_font(run, latin='黑体', ea='黑体', size=Pt(16))
    run.font.color.rgb = RGBColor(100, 100, 100)

    doc.add_paragraph()
    doc.add_paragraph()

    # 信息栏
    info_items = [
        '院    系：______________________',
        '专    业：______________________',
        '姓    名：______________________',
        '学    号：______________________',
        '指导教师：______________________',
        '日    期：2026年6月',
    ]
    for item in info_items:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(item)
        _set_font(run, latin='仿宋', ea='仿宋', size=Pt(15))

    doc.add_page_break()

    # ────── 摘要 ──────
    _add_heading_custom(doc, '摘  要', level=1, number_str='')
    _add_paragraph(doc,
        '本报告围绕机械臂具身智能展开综合实验，基于LeRobot框架与MuJoCo物理仿真引擎，'
        '以ROBOTIS Open Manipulator Y六自由度机械臂为平台，完成"抓取杯子放置于盘子"的'
        '操作任务。实验涵盖仿真环境搭建、示教数据采集、视觉-语言-动作（VLA）策略训练与'
        '仿真部署全流程，分别实现了Action-Chunking Transformer (ACT)、pi0和SmolVLA三种'
        '模仿学习策略的部署与对比分析。实验结果表明，三种策略均能有效完成指定任务，验证了'
        '基于模仿学习的端到端视觉运动控制方法在机械臂操作任务中的可行性与有效性。'
    )

    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.first_line_indent = Cm(0.74)
    run = p.add_run('关键词：')
    _set_font(run, size=SIZE_BODY, bold=True)
    run = p.add_run('具身智能；机械臂；模仿学习；ACT；pi0；SmolVLA；MuJoCo；LeRobot')
    _set_font(run, size=SIZE_BODY)

    doc.add_page_break()

    # ────── 目录 ──────
    _add_heading_custom(doc, '目  录', level=1, number_str='')
    _add_paragraph(doc, '（请在 Word 中右键目录区域 → 更新域 → 更新整个目录，即可自动生成）',
                   size=SIZE_TOC, first_line_indent=False)
    _insert_toc(doc)
    doc.add_page_break()

    # ═══════════════════════════════════════════════════
    # 第1章  引言
    # ═══════════════════════════════════════════════════
    _add_heading_custom(doc, '引言', level=1, number_str='1')

    _add_heading_custom(doc, '实验背景', level=2, number_str='1.1')
    _add_paragraph(doc,
        '具身智能（Embodied Intelligence）是人工智能领域的前沿方向，旨在使智能体在物理'
        '环境中实现感知、决策与行动的闭环交互。机械臂作为具身智能的重要载体，其操作技能的'
        '自主学习与泛化能力是当前研究的核心挑战。'
    )
    _add_paragraph(doc,
        '传统的机器人编程依赖精确的运动规划与人工示教，难以适应多样化、非结构化的操作场景。'
        '近年来，模仿学习（Imitation Learning）与视觉-语言-动作模型（Vision-Language-Action, '
        'VLA）的快速发展，为机器人技能学习提供了新的范式：通过人类遥操作采集示范数据，训练'
        '端到端的神经网络策略，使机器人能够从视觉输入直接输出动作指令。'
    )

    _add_heading_custom(doc, '实验目标', level=2, number_str='1.2')
    _add_paragraph(doc,
        '本实验旨在构建完整的机械臂具身智能实验流程，具体目标包括：（1）搭建基于MuJoCo的'
        '仿真环境与ROBOTIS OMY机械臂模型；（2）通过键盘遥操作采集示教数据；（3）训练并部署'
        'ACT、pi0、SmolVLA三种模仿学习策略；（4）对比分析不同策略的性能特点。'
    )

    # ═══════════════════════════════════════════════════
    # 第2章  实验平台与环境
    # ═══════════════════════════════════════════════════
    _add_heading_custom(doc, '实验平台与环境', level=1, number_str='2')

    _add_heading_custom(doc, '硬件与软件平台', level=2, number_str='2.1')
    _add_paragraph(doc,
        '本实验基于Windows 11操作系统，使用Python 3.10作为开发语言。核心依赖库包括：'
        'MuJoCo 3.1.6物理引擎、PyTorch 2.6.0深度学习框架、HuggingFace LeRobot框架'
        '以及Transformers 4.50.3。GPU加速采用NVIDIA CUDA 12.4。'
    )

    _add_table_caption(doc, '表2-1  核心软件环境配置')
    _make_table(doc,
        ['组件', '版本/规格', '用途'],
        [
            ['操作系统', 'Windows 11', '开发运行平台'],
            ['Python', '3.10', '编程语言'],
            ['MuJoCo', '3.1.6', '物理仿真引擎'],
            ['PyTorch', '2.6.0 (CUDA 12.4)', '深度学习框架'],
            ['LeRobot', 'GitHub @10b7b35', '机器人学习框架'],
            ['Transformers', '4.50.3', '模型加载与推理'],
            ['Matplotlib', '最新版', '数据可视化'],
            ['SciPy', '最新版', '科学计算'],
            ['WandB', '最新版', '训练日志与监控'],
        ],
        col_widths=[4.5, 5.0, 5.5]
    )
    _add_paragraph(doc, '')  # 空行

    _add_heading_custom(doc, '仿真环境架构', level=2, number_str='2.2')
    _add_paragraph(doc,
        '仿真环境基于MuJoCo物理引擎搭建，场景包括桌面、ROBOTIS OMY六自由度机械臂、'
        '待操作物体（杯子）及目标位置（盘子）。环境提供多视角相机：前方视角（agentview）、'
        '顶部视角（topview）、侧面视角（sideview）及腕部视角（egocentric）。'
        '机械臂末端执行器为平行爪夹持器，具有6个旋转关节和1个夹持器自由度。'
    )

    _add_table_caption(doc, '表2-2  ROBOTIS OMY机械臂关键参数')
    _make_table(doc,
        ['参数项', '数值', '说明'],
        [
            ['自由度', '6 DOF + 1 Gripper', '6个旋转关节 + 1个夹持器'],
            ['关节名称', 'joint1 ~ joint6', '基座到末端的串联关节'],
            ['观测状态维度', '6维', '(x, y, z, roll, pitch, yaw)'],
            ['动作空间维度', '7维', '6个关节角度 + 1个夹持器'],
            ['动作控制方式', 'eef_pose / delta_joint', '末端位姿控制 / 关节增量控制'],
            ['图像分辨率', '256×256×3', 'RGB彩色图像'],
        ],
        col_widths=[4.5, 5.0, 5.5]
    )
    _add_paragraph(doc, '')

    _add_heading_custom(doc, '实验场景', level=2, number_str='2.3')
    _add_paragraph(doc,
        '基础实验场景（example_scene_y.xml）包含一个杯子和一个盘子，任务为"将杯子放到'
        '盘子上"。语言条件场景（example_scene_y2.xml）在基础场景上增加了多种物体（杯子'
        '变体、可乐罐、苹果、橘子等），支持不同的语言指令，以测试策略的指令跟随能力。'
    )
    _add_img(doc, 'teleop.gif', 4.5)
    _add_figure_caption(doc, '图2-1  仿真环境遥操作示意图')

    # ═══════════════════════════════════════════════════
    # 第3章  数据采集
    # ═══════════════════════════════════════════════════
    _add_heading_custom(doc, '数据采集', level=1, number_str='3')

    _add_heading_custom(doc, '遥操作方式', level=2, number_str='3.1')
    _add_paragraph(doc,
        '示教数据通过键盘遥操作采集。操作者通过键盘控制机械臂末端执行器的位姿，完成'
        '抓取杯子并放置到盘子的任务。控制映射如下：W/A/S/D键控制XY平面移动，R/F键控制'
        'Z轴升降，Q/E键控制倾斜角度，方向键控制其余旋转自由度，空格键切换夹持器开合状态，'
        'Z键重置环境并丢弃当前回合数据。'
    )

    _add_heading_custom(doc, '数据集格式', level=2, number_str='3.2')
    _add_paragraph(doc,
        '数据集采用HuggingFace LeRobot v2.1标准格式，以Parquet二进制文件存储，包含以下'
        '特征字段：视觉观测（agentview图像256×256×3和wrist_image腕部图像256×256×3）、'
        '状态观测（末端执行器6维位姿：x, y, z, roll, pitch, yaw）、动作指令（7维：6个关节'
        '角度 + 1个夹持器）、目标物体初始位姿（6维，仅元数据）。数据采集频率为20 FPS。'
    )

    _add_table_caption(doc, '表3-1  数据集特征字段')
    _make_table(doc,
        ['特征名', '数据类型', '维度', '说明'],
        [
            ['observation.image', 'image', '256×256×3', '前方视角RGB图像'],
            ['observation.wrist_image', 'image', '256×256×3', '腕部视角RGB图像'],
            ['observation.state', 'float32', '6', '末端执行器位姿'],
            ['action', 'float32', '7', '关节角度(6) + 夹持器(1)'],
        ],
        col_widths=[4.5, 3.5, 3.0, 4.0]
    )
    _add_paragraph(doc, '')

    _add_heading_custom(doc, '示例数据集', level=2, number_str='3.3')
    _add_paragraph(doc,
        '项目提供一份示例数据集（demo_data_example/），包含1个回合、137帧示教数据'
        '（约6.85秒），任务为"Put mug cup on the plate"。数据集目录结构包括data/（Parquet'
        '数据文件）和meta/（info.json统计信息、episodes.jsonl回合索引、tasks.jsonl任务描述），'
        '可供快速验证实验流程使用。'
    )
    _add_img(doc, 'data.gif', 4.5)
    _add_figure_caption(doc, '图3-1  示教数据回放可视化')

    # ═══════════════════════════════════════════════════
    # 第4章  策略训练与部署
    # ═══════════════════════════════════════════════════
    _add_heading_custom(doc, '策略训练与部署', level=1, number_str='4')

    # ── 4.1 ACT ──
    _add_heading_custom(doc, 'Action-Chunking Transformer (ACT)', level=2, number_str='4.1')
    _add_paragraph(doc,
        'ACT（Action-Chunking Transformer）是一种基于Transformer的模仿学习策略，其核心思想'
        '是将动作序列分块预测，通过时序一致性约束减少累积误差。本实验设置动作块大小chunk_size=10，'
        '模型接收视觉观测与状态信息，输出未来多个时间步的动作序列。在示例数据集上训练约30–60分钟。'
        '训练过程通过计算预测动作与真实动作之间的均方误差（MSE）来评估模型收敛情况。'
    )
    _add_img(doc, 'inference.png', 4.2)
    _add_figure_caption(doc, '图4-1  ACT策略推理误差曲线')
    _add_img(doc, 'rollout.gif', 4.5)
    _add_figure_caption(doc, '图4-2  ACT策略仿真部署效果')

    # ── 4.2 pi0 ──
    _add_heading_custom(doc, 'pi0策略', level=2, number_str='4.2')
    _add_paragraph(doc,
        'pi0是基于大规模预训练的视觉-语言-动作模型，具备强大的跨任务泛化能力。本实验在'
        '语言条件数据集上对pi0进行微调，训练配置为：动作块大小chunk_size=5，批次大小'
        'batch_size=16，训练步数20000步，每10000步保存一次检查点，使用WandB记录训练日志。'
        f'微调后的模型发布于HuggingFace（Jeongeun/omy_pnp_pi0）。'
    )
    _add_img(doc, 'wandb.png', 4.8)
    _add_figure_caption(doc, '图4-3  pi0训练WandB日志')
    _add_img(doc, 'rollout2.gif', 4.5)
    _add_figure_caption(doc, '图4-4  pi0策略仿真部署效果')

    # ── 4.3 SmolVLA ──
    _add_heading_custom(doc, 'SmolVLA策略', level=2, number_str='4.3')
    _add_paragraph(doc,
        'SmolVLA是轻量级视觉-语言-动作模型，在保持较小参数规模的同时具备多任务学习能力。'
        '训练配置与pi0一致：chunk_size=5，n_action_steps=5，batch_size=16，训练20000步。'
        f'微调模型发布于HuggingFace（Jeongeun/omy_pnp_smolvla）。SmolVLA在推理效率上具有优势，'
        '适合资源受限的部署场景。'
    )
    _add_img(doc, 'wandb2.png', 4.8)
    _add_figure_caption(doc, '图4-5  SmolVLA训练WandB日志')
    _add_img(doc, 'rollout3.gif', 4.5)
    _add_figure_caption(doc, '图4-6  SmolVLA策略仿真部署效果')

    # ═══════════════════════════════════════════════════
    # 第5章  结果对比与分析
    # ═══════════════════════════════════════════════════
    _add_heading_custom(doc, '结果对比与分析', level=1, number_str='5')

    _add_heading_custom(doc, '三种策略对比', level=2, number_str='5.1')
    _add_paragraph(doc,
        '三种策略在相同的机械臂操作任务上均完成了"抓取杯子并放置到盘子"的任务目标，'
        '验证了模仿学习在机械臂操作中的有效性。以下从模型类型、训练配置和适用场景等方面'
        '进行对比分析。'
    )

    _add_table_caption(doc, '表5-1  三种策略对比')
    _make_table(doc,
        ['策略', '模型类型', '动作块大小', '训练步数', '特点'],
        [
            ['ACT', 'Action-Chunking Transformer', '10', '自定义', '轻量，适合单一任务快速训练'],
            ['pi0', '预训练VLA（大规模）', '5', '20,000', '泛化能力强，支持语言指令'],
            ['SmolVLA', '轻量VLA', '5', '20,000', '参数少，推理效率高'],
        ],
        col_widths=[2.5, 4.5, 2.5, 2.5, 4.0]
    )
    _add_paragraph(doc, '')

    _add_heading_custom(doc, '分析与讨论', level=2, number_str='5.2')
    _add_paragraph(doc,
        '（1）ACT策略：作为从零训练的Transformer模型，ACT能够有效捕捉动作序列的时序依赖'
        '关系。chunk_size=10的设置使模型能够一次预测多步动作，减少了开环控制中的累积误差。'
        '但ACT缺乏语言理解能力，仅能完成固定的单一任务，泛化性有限。'
    )
    _add_paragraph(doc,
        '（2）pi0策略：作为大规模预训练VLA模型，pi0在微调后展现出优越的任务执行能力和'
        '泛化性能。受益于预训练阶段学习到的丰富视觉-语言表征，pi0能够理解自然语言指令并'
        '执行对应操作，适合复杂的多任务场景。但其模型参数量较大，对硬件资源要求较高。'
    )
    _add_paragraph(doc,
        '（3）SmolVLA策略：在保持VLA模型核心能力的同时，通过模型压缩技术显著降低了参数'
        '规模。SmolVLA在推理速度上具有优势，更适用于资源受限的实际部署场景，是模型效率'
        '与任务性能之间较好的平衡方案。'
    )

    # ═══════════════════════════════════════════════════
    # 第6章  总结与展望
    # ═══════════════════════════════════════════════════
    _add_heading_custom(doc, '总结与展望', level=1, number_str='6')

    _add_heading_custom(doc, '实验总结', level=2, number_str='6.1')
    _add_paragraph(doc,
        '本实验完成了基于LeRobot框架与MuJoCo仿真引擎的机械臂具身智能综合实验，实现了'
        '从环境搭建、数据采集、模型训练到仿真部署的完整流程。实验成功部署了ACT、pi0和'
        'SmolVLA三种模仿学习策略，验证了端到端视觉运动控制方法在机械臂操作任务中的有效性。'
        '通过对比分析，明确了各策略的适用场景与性能特点，为后续研究提供了实验基础。'
    )

    _add_heading_custom(doc, '展望', level=2, number_str='6.2')
    _add_paragraph(doc,
        '未来工作可从以下方向展开：（1）增加更复杂的多步骤操作任务，如堆叠、插入等精细操作；'
        '（2）引入力觉反馈等更多传感模态，提升策略的鲁棒性；（3）探索Sim-to-Real迁移，'
        '将仿真中训练的策略部署到真实ROBOTIS OMY机械臂上；（4）研究基于人类反馈的强化学习'
        '（RLHF）进一步优化策略性能。'
    )

    # ═══════════════════════════════════════════════════
    # 参考文献
    # ═══════════════════════════════════════════════════
    _add_heading_custom(doc, '参考文献', level=1, number_str='')

    refs = [
        '[1] Zhao T Z, Kumar V, Levine S, et al. Learning Fine-Grained Bimanual Manipulation with Low-Cost Hardware[C]. RSS, 2023.',
        '[2] Kim B, et al. OpenVLA: An Open-Source Vision-Language-Action Model[C]. CoRL, 2024.',
        '[3] Black K, et al. π₀: A Vision-Language-Action Flow Model for General Robot Control[C]. 2024.',
        '[4] Cadene R, et al. LeRobot: Open-Source Robot Learning[EB/OL]. HuggingFace, 2024. https://github.com/huggingface/lerobot.',
        '[5] Todorov E, Erez T, Tassa Y. MuJoCo: A Physics Engine for Model-Based Control[C]. IROS, 2012.',
        '[6] ROBOTIS. ROBOTIS Open Manipulator Y[EB/OL]. https://emanual.robotis.com/docs/en/platform/openmanipulator_y/.',
    ]
    for ref in refs:
        _add_paragraph(doc, ref, size=SIZE_BODY, first_line_indent=False,
                       space_before=0, space_after=Pt(1), line_spacing=1.3)

    # ────── 页脚页码 ──────
    _add_page_number_footer(doc)

    # ────── 保存 ──────
    doc.save(OUTPUT_PATH)
    print(f'报告已生成: {OUTPUT_PATH}')


if __name__ == '__main__':
    create_report()
