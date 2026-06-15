#!/usr/bin/env python3
"""
Generate a professional PPTX presentation about the LeRobot-MuJoCo Tutorial project.
机械臂具身智能综合实验报告 - PPT 生成脚本 (带插图版本)
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

BASE_DIR = r"D:\body_intelligence\mechanical_arm\lerobot-mujoco-tutorial-master"
MEDIA_DIR = os.path.join(BASE_DIR, "media")
SNAPSHOT_DIR = os.path.join(MEDIA_DIR, "_snapshots")

# ── Color Palette ───────────────────────────────────────────────────────
PRIMARY    = RGBColor(0x1A, 0x3C, 0x6E)
SECONDARY  = RGBColor(0x2D, 0x5F, 0xA0)
ACCENT     = RGBColor(0xE8, 0x6A, 0x17)
LIGHT_BG   = RGBColor(0xF0, 0xF4, 0xF8)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
BLACK      = RGBColor(0x00, 0x00, 0x00)
DARK_GRAY  = RGBColor(0x33, 0x33, 0x33)
MED_GRAY   = RGBColor(0x66, 0x66, 0x66)
LIGHT_GRAY = RGBColor(0xCC, 0xCC, 0xCC)
GREEN      = RGBColor(0x27, 0xAE, 0x60)
RED_ACCENT = RGBColor(0xC0, 0x39, 0x2B)

# ── Image paths ──────────────────────────────────────────────────────────
def img_path(filename):
    """Return full path, preferring PNG snapshot over GIF."""
    name, ext = os.path.splitext(filename)
    if ext.lower() == '.gif':
        png = os.path.join(SNAPSHOT_DIR, name + '.png')
        if os.path.exists(png):
            return png
    full = os.path.join(MEDIA_DIR, filename)
    if os.path.exists(full):
        return full
    return None

# ── Helper Functions ────────────────────────────────────────────────────
def add_background(slide, color=LIGHT_BG):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, left, top, width, height, color, opacity=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_textbox(slide, left, top, width, height, text, font_size=18,
                color=BLACK, bold=False, alignment=PP_ALIGN.LEFT,
                font_name="Microsoft YaHei"):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox

def add_rich_textbox(slide, left, top, width, height, lines):
    """lines: list of [(text, font_size, color, bold, font_name?, alignment?)]"""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, line_data in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        text, font_size, color, bold = line_data[:4]
        font_name = line_data[4] if len(line_data) > 4 else "Microsoft YaHei"
        alignment = line_data[5] if len(line_data) > 5 else PP_ALIGN.LEFT
        p.text = text
        p.font.size = Pt(font_size)
        p.font.color.rgb = color
        p.font.bold = bold
        p.font.name = font_name
        p.alignment = alignment
        p.space_after = Pt(4)
    return txBox

def add_bullet_textbox(slide, left, top, width, height, items, font_size=16,
                       color=DARK_GRAY, bullet_char="▸", font_name="Microsoft YaHei"):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"{bullet_char} {item}"
        p.font.size = Pt(font_size)
        p.font.color.rgb = color
        p.font.name = font_name
        p.space_after = Pt(6)
    return txBox

def add_title_bar(slide, title_text, subtitle_text=None):
    add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(1.2), PRIMARY)
    add_textbox(slide, Inches(0.8), Inches(0.2), Inches(11), Inches(0.7),
                title_text, font_size=32, color=WHITE, bold=True)
    if subtitle_text:
        add_textbox(slide, Inches(0.8), Inches(0.7), Inches(11), Inches(0.4),
                    subtitle_text, font_size=14, color=RGBColor(0xBB, 0xCC, 0xDD))

def add_page_number(slide, num, total):
    add_textbox(slide, Inches(12.0), Inches(7.1), Inches(1.2), Inches(0.3),
                f"{num} / {total}", font_size=10, color=MED_GRAY,
                alignment=PP_ALIGN.RIGHT)

def add_footer_bar(slide):
    add_rect(slide, Inches(0), Inches(7.15), Inches(13.333), Inches(0.05), ACCENT)

def add_image_safe(slide, filename, left, top, width=None, height=None):
    """Safely insert an image from media folder. Returns True if successful."""
    path = img_path(filename)
    if path:
        kw = {}
        if width: kw['width'] = width
        if height: kw['height'] = height
        slide.shapes.add_picture(path, left, top, **kw)
        return True
    else:
        # Placeholder
        add_rect(slide, left, top, width or Inches(3), height or Inches(2), LIGHT_GRAY)
        add_textbox(slide, left, top, width or Inches(3), height or Inches(2),
                    f"[图片缺失: {filename}]", font_size=10, color=MED_GRAY,
                    alignment=PP_ALIGN.CENTER)
        return False

# ── Create Presentation ─────────────────────────────────────────────────
prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)

TOTAL_SLIDES = 20  # +2 slides for image integrations

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 1: COVER PAGE                                                    ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, PRIMARY)
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(7.5), PRIMARY)
add_rect(slide, Inches(0), Inches(3.3), Inches(13.333), Inches(0.04), ACCENT)

add_textbox(slide, Inches(1.5), Inches(1.5), Inches(10.3), Inches(1.0),
            "机械臂具身智能综合实验", font_size=46, color=WHITE, bold=True,
            alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1.5), Inches(2.2), Inches(10.3), Inches(0.8),
            "基于 LeRobot + MuJoCo 的机器人模仿学习实战教程", font_size=24,
            color=RGBColor(0xAA, 0xBB, 0xDD), alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1.5), Inches(3.8), Inches(10.3), Inches(0.8),
            "Robot Imitation Learning with LeRobot & MuJoCo", font_size=20,
            color=RGBColor(0x88, 0x99, 0xBB), alignment=PP_ALIGN.CENTER)

desc_lines = [
    ("📋 涵盖内容：数据采集 → 模型训练 → 策略部署全流程", 16, RGBColor(0xDD, 0xDD, 0xEE), False),
    ("🤖 机器人平台：ROBOTIS Open Manipulator Y 六轴机械臂", 16, RGBColor(0xDD, 0xDD, 0xEE), False),
    ("🧠 算法模型：ACT / pi0 / SmolVLA 三种策略对比", 16, RGBColor(0xDD, 0xDD, 0xEE), False),
    ("💬 扩展任务：语言条件驱动的视觉-语言-动作 (VLA) 模型", 16, RGBColor(0xDD, 0xDD, 0xEE), False),
]
add_rich_textbox(slide, Inches(2.0), Inches(4.5), Inches(9.3), Inches(2.0), desc_lines)

add_textbox(slide, Inches(1.5), Inches(6.5), Inches(10.3), Inches(0.4),
            "实验平台：MuJoCo 3.1.6  |  PyTorch 2.6.0  |  LeRobot v2.1  |  HuggingFace Hub",
            font_size=12, color=MED_GRAY, alignment=PP_ALIGN.CENTER)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 2: AGENDA                                                        ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "📑 目录 CONTENTS")
add_footer_bar(slide)
add_page_number(slide, 2, TOTAL_SLIDES)

agenda_items = [
    ("01", "项目概述与背景", "了解具身智能、模仿学习与项目目标"),
    ("02", "技术栈与依赖", "MuJoCo · LeRobot · PyTorch · HuggingFace 生态系统"),
    ("03", "仿真环境构建", "ROBOTIS OMY 机器人 · 场景配置 · 逆运动学"),
    ("04", "数据采集流程", "键盘遥操作 · LeRobot 数据集格式 v2.1"),
    ("05", "模型训练 (ACT)", "Action Chunking Transformer 架构与训练"),
    ("06", "语言条件任务 & VLA", "pi0 · SmolVLA 视觉-语言-动作模型"),
    ("07", "策略部署与评估", "闭环控制 · 时间集成 · 成功率对比"),
    ("08", "实验总结与展望", "关键发现 · 模型对比 · 后续方向"),
]

for i, (num, title, desc) in enumerate(agenda_items):
    y = Inches(1.5) + Inches(i * 0.7)
    row_color = PRIMARY if i % 2 == 0 else SECONDARY
    add_rect(slide, Inches(1.0), y, Inches(0.6), Inches(0.55), row_color)
    add_textbox(slide, Inches(1.1), y + Inches(0.05), Inches(0.5), Inches(0.45),
                num, font_size=20, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    add_textbox(slide, Inches(1.9), y + Inches(0.02), Inches(3.5), Inches(0.3),
                title, font_size=18, color=PRIMARY, bold=True)
    add_textbox(slide, Inches(1.9), y + Inches(0.3), Inches(5.0), Inches(0.25),
                desc, font_size=11, color=MED_GRAY)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 3: PROJECT OVERVIEW + teleop image                               ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "01 项目概述与背景", "Project Overview & Background")
add_footer_bar(slide)
add_page_number(slide, 3, TOTAL_SLIDES)

# Left: What is this project
add_textbox(slide, Inches(0.8), Inches(1.5), Inches(5.5), Inches(0.4),
            "🎯 项目目标", font_size=22, color=PRIMARY, bold=True)
goal_items = [
    "构建端到端的机器人模仿学习完整工作流 (End-to-End Pipeline)",
    "在 MuJoCo 物理仿真环境中控制六轴机械臂完成抓取-放置任务",
    "训练三种策略 (ACT / pi0 / SmolVLA) 并对比性能差异",
    "探索视觉-语言-动作 (VLA) 模型在具身智能中的应用",
    "提供可复现、可扩展的开源教程，降低入门门槛",
]
add_bullet_textbox(slide, Inches(0.8), Inches(2.0), Inches(5.5), Inches(2.5),
                   goal_items, font_size=14, color=DARK_GRAY)

# Right: Simulation screenshot
add_textbox(slide, Inches(7.0), Inches(1.5), Inches(5.5), Inches(0.4),
            "📸 仿真环境预览", font_size=20, color=PRIMARY, bold=True)

add_rect(slide, Inches(7.0), Inches(2.0), Inches(5.7), Inches(3.4), WHITE)
add_image_safe(slide, 'teleop.gif', Inches(7.15), Inches(2.1), width=Inches(5.4))
add_textbox(slide, Inches(7.0), Inches(5.3), Inches(5.7), Inches(0.3),
            "图1-1  MuJoCo仿真环境中的ROBOTIS OMY机械臂遥操作", font_size=10,
            color=MED_GRAY, alignment=PP_ALIGN.CENTER)

# Bottom: Pipeline overview
add_rect(slide, Inches(0.8), Inches(5.8), Inches(11.7), Inches(0.45), SECONDARY)
add_textbox(slide, Inches(1.0), Inches(5.85), Inches(11.3), Inches(0.35),
            "完整工作流：仿真环境搭建 → 遥操作数据采集 → 数据集制作 → 模型训练 → 策略部署 → 性能评估",
            font_size=13, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

stages = ["🏗️ 环境搭建", "🎮 数据采集", "📦 数据集制作", "🧠 模型训练", "🚀 策略部署", "📊 性能评估"]
for i, stage in enumerate(stages):
    x = Inches(0.9) + Inches(i * 2.0)
    add_textbox(slide, x, Inches(6.45), Inches(1.7), Inches(0.5),
                stage, font_size=11, color=DARK_GRAY, alignment=PP_ALIGN.CENTER)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 4: TECH STACK                                                    ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "02 技术栈与依赖", "Technology Stack & Dependencies")
add_footer_bar(slide)
add_page_number(slide, 4, TOTAL_SLIDES)

tech_cols = [
    ("🤖 仿真引擎", ["MuJoCo 3.1.6", "高保真刚体物理模拟", "4 路相机渲染", "键盘交互式遥操作", "Python 原生绑定"], PRIMARY),
    ("🧠 深度学习", ["PyTorch 2.6.0 + CUDA 12.4", "Transformers 4.50.3", "PaliGemma 视觉编码器", "Gemma 语言模型", "Flow Matching 动作头"], SECONDARY),
    ("📦 数据 & 模型", ["LeRobot v2.1 数据格式", "HuggingFace Datasets 3.4.1", "HuggingFace Hub 模型托管", "Parquet 列式存储", "WandB 训练监控"], RGBColor(0x1A, 0x6E, 0x3C)),
    ("🔧 辅助工具", ["Jupyter Notebook 交互开发", "OpenCV 图像处理", "python-pptx 报告生成", "Git LFS 大文件管理", "NumPy / SciPy 数值计算"], ACCENT),
]

for i, (title, items, color) in enumerate(tech_cols):
    x = Inches(0.6) + Inches(i * 3.15)
    add_rect(slide, x, Inches(1.6), Inches(2.9), Inches(4.8), WHITE)
    add_rect(slide, x, Inches(1.6), Inches(2.9), Inches(0.65), color)
    add_textbox(slide, x + Inches(0.15), Inches(1.68), Inches(2.6), Inches(0.5),
                title, font_size=16, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    for j, item in enumerate(items):
        add_textbox(slide, x + Inches(0.2), Inches(2.5) + Inches(j * 0.42),
                    Inches(2.5), Inches(0.35), f"•  {item}", font_size=12, color=DARK_GRAY)

add_textbox(slide, Inches(0.8), Inches(6.7), Inches(11.5), Inches(0.3),
            "⚠️ 版本要求：LeRobot 需使用特定 GitHub Commit (10b7b353)，不可直接 pip install lerobot | Python ≥ 3.10",
            font_size=11, color=RED_ACCENT)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 5: ROBOT SPECS                                                   ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "03 仿真环境：ROBOTIS Open Manipulator Y", "Robot Hardware & Simulation Environment")
add_footer_bar(slide)
add_page_number(slide, 5, TOTAL_SLIDES)

add_textbox(slide, Inches(0.8), Inches(1.5), Inches(5.5), Inches(0.4),
            "🔩 机器人规格", font_size=22, color=PRIMARY, bold=True)
spec_items = [
    "型号：ROBOTIS Open Manipulator Y (OMY)",
    "自由度 (DOF)：6 个旋转关节 + 1 个平行夹爪",
    "关节范围：每关节 ±360° (±6.283 rad)",
    "夹爪：4 个手指关节，范围 0~1.1",
    "末端执行器 (TCP)：tcp_link 坐标系",
]
add_bullet_textbox(slide, Inches(0.8), Inches(2.0), Inches(5.5), Inches(2.0),
                   spec_items, font_size=13, color=DARK_GRAY)

add_textbox(slide, Inches(0.8), Inches(4.0), Inches(5.5), Inches(0.4),
            "📷 相机配置 (4 路)", font_size=20, color=PRIMARY, bold=True)
cam_items = [
    "agentview (FOV 60°) — 主视角，策略输入",
    "topview (FOV 90°) — 俯视图",
    "sideview (FOV 90°) — 侧视图",
    "egocentric (FOV 90°) — 腕部相机，策略输入",
]
add_bullet_textbox(slide, Inches(0.8), Inches(4.3), Inches(5.5), Inches(1.5),
                   cam_items, font_size=12, color=DARK_GRAY)

# Right side: control + IK
add_textbox(slide, Inches(7.2), Inches(1.5), Inches(5.5), Inches(0.4),
            "🎮 控制模式 & IK", font_size=22, color=PRIMARY, bold=True)
actions = [
    ("eef_pose (末端位姿)", "增量式末端执行器位姿控制 (Δx,Δy,Δz,Δroll,Δpitch,Δyaw)"),
    ("delta_joint_angle (关节增量)", "增量式关节角度控制"),
    ("joint_angle (绝对关节角)", "绝对关节角度控制"),
    ("IK 方法", "增广雅可比矩阵 + 阻尼最小二乘法"),
]
y_pos = Inches(2.0)
for title, desc in actions:
    add_rect(slide, Inches(7.2), y_pos, Inches(5.3), Inches(0.65), WHITE)
    add_textbox(slide, Inches(7.4), y_pos + Inches(0.05), Inches(5.0), Inches(0.22),
                f"▸ {title}", font_size=14, color=PRIMARY, bold=True)
    add_textbox(slide, Inches(7.4), y_pos + Inches(0.32), Inches(5.0), Inches(0.25),
                desc, font_size=11, color=MED_GRAY)
    y_pos += Inches(0.75)

add_textbox(slide, Inches(7.2), Inches(5.1), Inches(5.5), Inches(0.4),
            "🔧 场景配置", font_size=20, color=PRIMARY, bold=True)
scene_items = [
    "XML/STL 模型文件 → MuJoCo Parser",
    "→ SimpleEnv 封装 → IK 求解器 → 键盘遥操作",
    "基础场景: example_scene_y.xml (1杯+1盘)",
    "语言场景: example_scene_y2.xml (2杯+1盘)",
]
add_bullet_textbox(slide, Inches(7.2), Inches(5.4), Inches(5.5), Inches(1.5),
                   scene_items, font_size=12, color=DARK_GRAY)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 6: CODE ARCHITECTURE                                             ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "03 仿真环境：代码架构", "Environment Code Architecture")
add_footer_bar(slide)
add_page_number(slide, 6, TOTAL_SLIDES)

modules = [
    ("mujoco_parser.py", "MuJoCo 核心封装", ["MinimalCallbacks 键盘/鼠标回调", "MuJoCoParserClass 状态管理/渲染", "Jacobian 计算 · IK 原料提取", "文本叠加 · RGB 覆盖 · 可视化"], PRIMARY),
    ("y_env.py / y_env2.py", "任务环境定义", ["SimpleEnv 基础抓取放置任务", "SimpleEnv2 语言条件扩展任务", "check_success() 自动成功检测", "遥操作循环 · 观测/动作接口"], SECONDARY),
    ("ik.py", "逆运动学求解", ["增广雅可比矩阵方法", "阻尼最小二乘 (DLS) 优化", "关节限位裁剪", "位姿误差收敛判定"], RGBColor(0x1A, 0x6E, 0x3C)),
    ("utils.py / transforms.py", "工具 & 数学库", ["物体随机生成 (ObjectSpawner)", "旋转矩阵 ↔ 欧拉角 ↔ 四元数", "Rodrigues 公式 · 刚体变换", "图像叠加 · 轨迹分析"], ACCENT),
]

for i, (file, desc, details, color) in enumerate(modules):
    x = Inches(0.5) + Inches(i * 3.15)
    add_rect(slide, x, Inches(1.6), Inches(2.95), Inches(4.8), WHITE)
    add_rect(slide, x, Inches(1.6), Inches(2.95), Inches(0.55), color)
    add_textbox(slide, x + Inches(0.1), Inches(1.65), Inches(2.75), Inches(0.45),
                file, font_size=14, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    add_textbox(slide, x + Inches(0.15), Inches(2.3), Inches(2.65), Inches(0.3),
                desc, font_size=11, color=MED_GRAY)
    for j, detail in enumerate(details):
        add_textbox(slide, x + Inches(0.15), Inches(2.7) + Inches(j * 0.42),
                    Inches(2.65), Inches(0.35), f"•  {detail}", font_size=11, color=DARK_GRAY)

add_textbox(slide, Inches(0.8), Inches(6.7), Inches(11.5), Inches(0.3),
            "🔄 数据流：MuJoCo XML 场景 → Parser 解析 → Env 封装 → IK 求解 → 键盘控制 → 观测/动作输出",
            font_size=12, color=SECONDARY, bold=True)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 7: TELEOP DATA COLLECTION + teleop image                         ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "04 数据采集：键盘遥操作", "Data Collection via Keyboard Teleoperation")
add_footer_bar(slide)
add_page_number(slide, 7, TOTAL_SLIDES)

# Left: control scheme (compact)
add_textbox(slide, Inches(0.8), Inches(1.5), Inches(5.0), Inches(0.4),
            "⌨️ 键盘映射", font_size=20, color=PRIMARY, bold=True)
controls = [
    ("W/A/S/D", "末端平移 X/Y"), ("R/F", "末端升降 Z"),
    ("Q/E", "偏航 Yaw"), ("↑↓←→", "俯仰/翻滚 Pitch/Roll"),
    ("Space", "切换夹爪 开/关"), ("Z", "重置环境"),
]
y_pos = Inches(2.0)
for i, (key, action) in enumerate(controls):
    col = i % 2
    row = i // 2
    x = Inches(0.8) + Inches(col * 2.5)
    y = y_pos + Inches(row * 0.48)
    add_rect(slide, x, y, Inches(1.1), Inches(0.38), PRIMARY)
    add_textbox(slide, x + Inches(0.05), y + Inches(0.04), Inches(1.0), Inches(0.3),
                key, font_size=10, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    add_textbox(slide, x + Inches(1.2), y + Inches(0.04), Inches(1.2), Inches(0.3),
                action, font_size=11, color=DARK_GRAY)

# Data flow
add_textbox(slide, Inches(0.8), Inches(3.6), Inches(5.0), Inches(0.4),
            "📊 采集流程", font_size=20, color=PRIMARY, bold=True)
flow_items = [
    "1️⃣ 初始化 LeRobotDataset (fps=20)",
    "2️⃣ 打开 MuJoCo Viewer",
    "3️⃣ 键盘遥操作机械臂",
    "4️⃣ 每帧记录：图像 (2路) + 状态 + 动作",
    "5️⃣ check_success() 检测完成",
    "6️⃣ 自动保存 Episode → Parquet",
]
add_bullet_textbox(slide, Inches(0.8), Inches(3.95), Inches(5.0), Inches(2.5),
                   flow_items, font_size=12, color=DARK_GRAY)

# Right: teleop screenshot
add_textbox(slide, Inches(6.3), Inches(1.5), Inches(6.5), Inches(0.4),
            "📸 遥操作界面", font_size=20, color=PRIMARY, bold=True)
add_rect(slide, Inches(6.3), Inches(2.0), Inches(6.6), Inches(3.8), WHITE)
add_image_safe(slide, 'teleop.gif', Inches(6.45), Inches(2.1), width=Inches(6.3))
add_textbox(slide, Inches(6.3), Inches(5.7), Inches(6.6), Inches(0.3),
            "图4-1  仿真环境遥操作示意图", font_size=10, color=MED_GRAY, alignment=PP_ALIGN.CENTER)

# Spec text
add_textbox(slide, Inches(0.8), Inches(6.2), Inches(11.5), Inches(0.7),
            "📋 数据规格: 20 FPS | 256×256 RGB | 状态6-DOF | 动作7维 (6关节+1夹爪) | 基础任务 ~20 eps | 语言任务 ~20 eps",
            font_size=12, color=SECONDARY, bold=True)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 8: LeRobot DATASET FORMAT                                        ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "04 LeRobot 数据集格式 v2.1", "LeRobot Dataset Standard")
add_footer_bar(slide)
add_page_number(slide, 8, TOTAL_SLIDES)

add_textbox(slide, Inches(0.8), Inches(1.5), Inches(5.5), Inches(0.4),
            "📁 目录结构", font_size=22, color=PRIMARY, bold=True)
tree_text = """demo_data/
├── data/
│   └── chunk-000/
│       ├── episode_000000.parquet
│       └── ...
└── meta/
    ├── info.json          # 数据集元信息
    ├── episodes.jsonl     # Episode 边界 & 标签
    ├── stats.json         # 特征统计 (均值/标准差)
    └── tasks.jsonl        # 任务字符串映射"""
add_textbox(slide, Inches(0.8), Inches(2.0), Inches(5.5), Inches(3.5),
            tree_text, font_size=12, color=DARK_GRAY, font_name="Consolas")

add_textbox(slide, Inches(7.2), Inches(1.5), Inches(5.5), Inches(0.4),
            "📋 特征字段", font_size=22, color=PRIMARY, bold=True)

features = [
    ("observation.image", "(256,256,3)", "uint8", "主视角 RGB"),
    ("observation.wrist_image", "(256,256,3)", "uint8", "腕部 RGB"),
    ("observation.state", "(6,)", "float32", "末端位姿 xyzrpy"),
    ("action", "(7,)", "float32", "6关节角+1夹爪"),
    ("obj_init", "(6,)/(9,)", "float32", "物体初始位姿"),
    ("timestamp", "(1,)", "float32", "时间戳"),
    ("frame_index", "(1,)", "int64", "帧索引"),
    ("episode_index", "(1,)", "int64", "Episode ID"),
    ("task_index", "(1,)", "int64", "任务标签ID"),
]

y_pos = Inches(2.0)
add_rect(slide, Inches(7.2), y_pos, Inches(5.5), Inches(0.35), PRIMARY)
for j, (hdr, w) in enumerate([("特征名", 2.5), ("形状", 1.2), ("类型", 0.7), ("描述", 1.1)]):
    x_offsets = [Inches(7.2), Inches(9.7), Inches(10.9), Inches(11.6)]
    hdr_widths = [Inches(2.5), Inches(1.2), Inches(0.7), Inches(1.1)]
    add_textbox(slide, x_offsets[j], y_pos + Inches(0.03), hdr_widths[j], Inches(0.28),
                hdr, font_size=10, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

y_pos += Inches(0.38)
for idx, (name, shape, dtype, desc) in enumerate(features):
    bg_color = WHITE if idx % 2 == 0 else RGBColor(0xF5, 0xF5, 0xF5)
    add_rect(slide, Inches(7.2), y_pos, Inches(5.5), Inches(0.32), bg_color)
    x_offsets = [Inches(7.2), Inches(9.7), Inches(10.9), Inches(11.6)]
    widths = [Inches(2.5), Inches(1.2), Inches(0.7), Inches(1.1)]
    for j, val in enumerate([name, shape, dtype, desc]):
        add_textbox(slide, x_offsets[j], y_pos + Inches(0.02), widths[j], Inches(0.28),
                    val, font_size=9, color=DARK_GRAY, alignment=PP_ALIGN.CENTER)
    y_pos += Inches(0.33)

add_textbox(slide, Inches(0.8), Inches(6.7), Inches(11.5), Inches(0.3),
            "💡 Parquet 列式存储格式，高效压缩、随机访问、跨语言读取；通过 HuggingFace Datasets 库直接加载",
            font_size=11, color=MED_GRAY)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 9: DATA VISUALIZATION + data.gif snapshot                        ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "04 数据可视化与回放", "Data Visualization & Replay")
add_footer_bar(slide)
add_page_number(slide, 9, TOTAL_SLIDES)

add_textbox(slide, Inches(0.8), Inches(1.5), Inches(5.8), Inches(0.4),
            "🔄 数据回放机制", font_size=20, color=PRIMARY, bold=True)
replay_items = [
    "创建 EpisodeSampler 按 episode 顺序采样",
    "重建 MuJoCo 仿真场景 (与采集一致)",
    "逐帧读取 Parquet → 恢复物体初始位姿",
    "重放动作序列 → 机械臂复现轨迹",
    "交叉验证：原始录屏 vs 仿真复现",
]
add_bullet_textbox(slide, Inches(0.8), Inches(2.0), Inches(5.8), Inches(2.5),
                   replay_items, font_size=13, color=DARK_GRAY)

# Data GIF snapshot
add_textbox(slide, Inches(7.2), Inches(1.5), Inches(5.5), Inches(0.4),
            "📸 数据回放可视化", font_size=20, color=PRIMARY, bold=True)
add_rect(slide, Inches(7.2), Inches(2.0), Inches(5.7), Inches(3.4), WHITE)
add_image_safe(slide, 'data.gif', Inches(7.35), Inches(2.1), width=Inches(5.4))
add_textbox(slide, Inches(7.2), Inches(5.3), Inches(5.7), Inches(0.3),
            "图4-2  示教数据回放可视化 — 左右对比验证", font_size=10,
            color=MED_GRAY, alignment=PP_ALIGN.CENTER)

# Analysis
add_textbox(slide, Inches(0.8), Inches(5.8), Inches(11.5), Inches(0.4),
            "🔍 分析维度", font_size=18, color=PRIMARY, bold=True)
analysis = [
    "动作平滑度：有限差分矩阵计算速度/加速度/加加速度",
    "成功率：check_success() 自动记录各 episode 完成状态",
    "数据分布统计：每 episode 帧数分布 · 物体位置分布 · 动作分布",
]
add_bullet_textbox(slide, Inches(0.8), Inches(6.15), Inches(11.5), Inches(0.8),
                   analysis, font_size=12, color=DARK_GRAY)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 10: ACT TRAINING + inference.png                                 ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "05 模型训练：ACT (Action Chunking Transformer)", "ACT Architecture & Training Pipeline")
add_footer_bar(slide)
add_page_number(slide, 10, TOTAL_SLIDES)

# Architecture
add_textbox(slide, Inches(0.8), Inches(1.5), Inches(6.0), Inches(0.4),
            "🏗️ ACT 网络架构", font_size=22, color=PRIMARY, bold=True)

arch_items = [
    ("视觉编码器 (ResNet-18)", "处理 observation.image 和 wrist_image，输出视觉特征嵌入"),
    ("CVAE 编码器 (Transformer)", "输入：视觉特征 + 关节状态 + 动作序列 → 潜在变量 z"),
    ("CVAE 解码器 (Transformer)", "输入：视觉特征 + 关节状态 + z → 预测动作块 (chunk=10)"),
    ("训练目标", "最小化动作重建误差 (MSE) + KL 散度正则化 (CVAE)"),
]
y_pos = Inches(2.0)
for title, desc in arch_items:
    add_rect(slide, Inches(0.8), y_pos, Inches(6.0), Inches(0.7), WHITE)
    add_textbox(slide, Inches(1.0), y_pos + Inches(0.05), Inches(5.5), Inches(0.22),
                title, font_size=14, color=PRIMARY, bold=True)
    add_textbox(slide, Inches(1.0), y_pos + Inches(0.32), Inches(5.5), Inches(0.35),
                desc, font_size=11, color=MED_GRAY)
    y_pos += Inches(0.8)

# ACT inference error curve
add_textbox(slide, Inches(7.2), Inches(1.5), Inches(5.5), Inches(0.4),
            "📊 ACT 训练误差曲线", font_size=20, color=PRIMARY, bold=True)
add_rect(slide, Inches(7.2), Inches(2.0), Inches(5.7), Inches(2.5), WHITE)
added = add_image_safe(slide, 'inference.png', Inches(7.35), Inches(2.1), width=Inches(5.4))
add_textbox(slide, Inches(7.2), Inches(4.4), Inches(5.7), Inches(0.3),
            "图5-1  ACT策略推理误差曲线 (inference.png)", font_size=10,
            color=MED_GRAY, alignment=PP_ALIGN.CENTER)

# Training params + innovations
add_textbox(slide, Inches(7.2), Inches(4.9), Inches(5.5), Inches(0.4),
            "⚙️ 训练参数 & 创新", font_size=20, color=PRIMARY, bold=True)
training_details = [
    "优化器：Adam (lr=1e-4) | 3,000 steps",
    "图像增强：高斯噪声 (Gaussian Noise Aug)",
    "chunk_size = 10 | 时间集成 coeff=0.9",
    "核心创新：动作分块 + CVAE + 时间集成",
]
add_bullet_textbox(slide, Inches(7.2), Inches(5.25), Inches(5.5), Inches(1.5),
                   training_details, font_size=12, color=DARK_GRAY)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 11: TRAINING SCRIPT                                              ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "05 统一训练脚本：train_model.py", "Unified Training Script & YAML Configuration")
add_footer_bar(slide)
add_page_number(slide, 11, TOTAL_SLIDES)

add_textbox(slide, Inches(0.8), Inches(1.5), Inches(5.8), Inches(0.4),
            "📜 train_model.py 设计", font_size=22, color=PRIMARY, bold=True)
script_features = [
    "统一的训练入口：ACT / pi0 / SmolVLA 共用框架",
    "YAML 配置驱动：通过 .yaml 控制所有超参数",
    "自动加载预训练：lerobot/pi0 或 lerobot/smolvla_base",
    "混合精度 (GradScaler)：加速训练、节省显存",
    "断点续训：resume: true 从 checkpoint 恢复",
    "周期性保存：save_freq 控制 checkpoint 频率",
    "WandB 集成：实时记录 loss、学习率等指标",
]
add_bullet_textbox(slide, Inches(0.8), Inches(2.0), Inches(5.5), Inches(3.0),
                   script_features, font_size=13, color=DARK_GRAY)

add_textbox(slide, Inches(7.2), Inches(1.5), Inches(5.5), Inches(0.4),
            "⚙️ YAML 配置 (pi0_omy.yaml)", font_size=20, color=PRIMARY, bold=True)
yaml_text = """# 核心训练参数
chunk_size: 5          # 动作分块大小
n_action_steps: 5      # 执行步数
batch_size: 16         # 批次大小
steps: 20,000          # 总训练步数
save_freq: 10,000      # 保存频率
log_freq: 50           # 日志频率
eval_freq: -1          # -1=禁用评估

# 数据 & 模型
dataset_repo_id: "./demo_data_language"
# pi0: lerobot/pi0 (PaliGemma+Gemma)
# SmolVLA: lerobot/smolvla_base (轻量VLA)
resume: true           # 支持断点续训"""
add_textbox(slide, Inches(7.2), Inches(2.0), Inches(5.5), Inches(4.0),
            yaml_text, font_size=10, color=DARK_GRAY, font_name="Consolas")

add_textbox(slide, Inches(0.8), Inches(5.5), Inches(11.5), Inches(0.4),
            "🔄 训练循环：加载数据 → 前向传播 → 计算 Loss → 梯度缩放 → 反向传播 → 优化器 → 周期保存 & 日志",
            font_size=13, color=SECONDARY, bold=True)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 12: LANGUAGE ENV & VLA — with rollout images                     ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "06 语言条件任务 & VLA 模型", "Language-Conditioned Tasks & VLA Models")
add_footer_bar(slide)
add_page_number(slide, 12, TOTAL_SLIDES)

add_textbox(slide, Inches(0.8), Inches(1.5), Inches(5.8), Inches(0.4),
            "🗣️ 语言条件任务", font_size=22, color=PRIMARY, bold=True)
task_items = [
    "场景升级：2 个杯子 (红色 + 蓝色) + 1 个盘子",
    '随机指令："Put the red mug on the plate"',
    '随机指令："Put the blue mug on the plate"',
    "成功条件动态调整：根据指令判断目标",
    "要求：理解语言 + 识别颜色 + 执行动作",
]
add_bullet_textbox(slide, Inches(0.8), Inches(2.0), Inches(5.8), Inches(2.0),
                   task_items, font_size=13, color=DARK_GRAY)

# Few-shot
add_textbox(slide, Inches(0.8), Inches(4.3), Inches(5.8), Inches(0.4),
            "✨ 少样本微调 (Few-Shot)", font_size=18, color=ACCENT, bold=True)
fewshot_items = [
    "仅需 ~20 个 episode (~2000-3000 帧) 即可",
    "预训练知识迁移 → 新任务快速适应",
    "语言理解泛化到训练集未见组合",
]
add_bullet_textbox(slide, Inches(0.8), Inches(4.65), Inches(5.8), Inches(1.2),
                   fewshot_items, font_size=12, color=DARK_GRAY, bullet_char="✦")

# VLA model cards
add_textbox(slide, Inches(7.2), Inches(1.5), Inches(5.5), Inches(0.4),
            "🤖 VLA 模型对比", font_size=22, color=PRIMARY, bold=True)

# pi0
add_rect(slide, Inches(7.2), Inches(2.0), Inches(5.3), Inches(1.8), WHITE)
add_rect(slide, Inches(7.2), Inches(2.0), Inches(5.3), Inches(0.45), PRIMARY)
add_textbox(slide, Inches(7.4), Inches(2.05), Inches(4.9), Inches(0.35),
            "pi0 (Physical Intelligence)", font_size=15, color=WHITE, bold=True)
pi0_items = [
    "视觉：PaliGemma (SigLIP + Gemma)",
    "语言：Gemma 18层, hidden_dim=2048",
    "动作：Flow Matching 流匹配头",
    "预训练：lerobot/pi0 → 微调 20,000 steps",
]
add_bullet_textbox(slide, Inches(7.4), Inches(2.55), Inches(4.9), Inches(1.2),
                   pi0_items, font_size=10, color=DARK_GRAY)

# SmolVLA
add_rect(slide, Inches(7.2), Inches(4.0), Inches(5.3), Inches(1.5), WHITE)
add_rect(slide, Inches(7.2), Inches(4.0), Inches(5.3), Inches(0.45), SECONDARY)
add_textbox(slide, Inches(7.4), Inches(4.05), Inches(4.9), Inches(0.35),
            "SmolVLA (轻量级 VLA)", font_size=15, color=WHITE, bold=True)
smol_items = [
    "轻量化设计，适合资源受限环境",
    "同样支持语言指令条件 + Flow Matching",
    "预训练：lerobot/smolvla_base",
]
add_bullet_textbox(slide, Inches(7.4), Inches(4.55), Inches(4.9), Inches(0.9),
                   smol_items, font_size=10, color=DARK_GRAY)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 13: pi0 DEEP DIVE + WandB image                                  ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "06 pi0 模型深入解析与训练监控", "pi0 Model Architecture & Training Dashboard")
add_footer_bar(slide)
add_page_number(slide, 13, TOTAL_SLIDES)

# Architecture blocks
blocks = [
    ("📷 视觉编码", "PaliGemma 多模态视觉主干\nSigLIP 图像编码器\nGemma 文本编码器\n多模态表征融合", PRIMARY),
    ("🗣️ 语言理解", "自然语言指令条件输入\n\"Put the red mug on the plate\"\nGemma 18层 Transformer\n2048 维隐藏层", SECONDARY),
    ("🎯 动作生成", "Flow Matching 流匹配头\n从噪声逐步去噪\n输出 5 步动作块\n6关节+1夹爪 = 7维", RGBColor(0x1A, 0x6E, 0x3C)),
    ("🔄 预训练 & 微调", "lerobot/pi0 大规模预训练\n新任务数据微调\nHuggingFace Hub 托管\nJeongeun/omy_pnp_pi0", ACCENT),
]

for i, (title, desc, color) in enumerate(blocks):
    x = Inches(0.5) + Inches(i * 3.15)
    add_rect(slide, x, Inches(1.6), Inches(2.95), Inches(2.5), WHITE)
    add_rect(slide, x, Inches(1.6), Inches(2.95), Inches(0.55), color)
    add_textbox(slide, x + Inches(0.1), Inches(1.65), Inches(2.75), Inches(0.45),
                title, font_size=16, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    add_textbox(slide, x + Inches(0.2), Inches(2.3), Inches(2.55), Inches(1.6),
                desc, font_size=12, color=DARK_GRAY)

# WandB dashboard image
add_textbox(slide, Inches(0.8), Inches(4.4), Inches(11.5), Inches(0.4),
            "📊 pi0 训练监控 — WandB Dashboard", font_size=20, color=PRIMARY, bold=True)
add_rect(slide, Inches(0.8), Inches(4.8), Inches(7.0), Inches(2.2), WHITE)
add_image_safe(slide, 'wandb.png', Inches(0.95), Inches(4.9), width=Inches(6.7))
add_textbox(slide, Inches(0.8), Inches(6.9), Inches(7.0), Inches(0.25),
            "图6-1  pi0 训练过程中的 Loss、学习率等指标实时监控", font_size=10,
            color=MED_GRAY, alignment=PP_ALIGN.CENTER)

# Inference process
add_textbox(slide, Inches(8.3), Inches(4.4), Inches(4.5), Inches(0.4),
            "🔄 pi0 推理流程", font_size=18, color=PRIMARY, bold=True)
inference_steps = [
    ("Step 1", "接收 image + wrist_image + instruction"),
    ("Step 2", "PaliGemma 编码 → 多模态特征"),
    ("Step 3", "Flow Matching N步迭代去噪"),
    ("Step 4", "输出 5 步 action chunk"),
    ("Step 5", "闭环：每步重推理→执行→观测"),
]
y_pos = Inches(4.85)
for step, desc in inference_steps:
    add_textbox(slide, Inches(8.5), y_pos, Inches(0.7), Inches(0.22),
                step, font_size=10, color=PRIMARY, bold=True)
    add_textbox(slide, Inches(9.2), y_pos, Inches(3.5), Inches(0.22),
                desc, font_size=10, color=DARK_GRAY)
    y_pos += Inches(0.28)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 14: S molVLA + WandB2 image                                      ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "06 SmolVLA 轻量级 VLA 模型", "SmolVLA: Lightweight Vision-Language-Action Model")
add_footer_bar(slide)
add_page_number(slide, 14, TOTAL_SLIDES)

add_textbox(slide, Inches(0.8), Inches(1.5), Inches(5.8), Inches(0.4),
            "💡 SmolVLA 设计理念", font_size=22, color=PRIMARY, bold=True)
smol_design = [
    "轻量化 VLA：在保持多模态能力的同时大幅减少参数量",
    "与 pi0 共享相同的数据格式和训练流程",
    "推理速度更快，适合资源受限的部署场景",
    "chunk_size=5, batch_size=16, 训练 20,000 steps",
    "发布于 HuggingFace: Jeongeun/omy_pnp_smolvla",
]
add_bullet_textbox(slide, Inches(0.8), Inches(2.0), Inches(5.8), Inches(2.2),
                   smol_design, font_size=13, color=DARK_GRAY)

add_textbox(slide, Inches(0.8), Inches(4.3), Inches(5.8), Inches(0.4),
            "📊 SmolVLA 训练监控 — WandB Dashboard", font_size=18, color=PRIMARY, bold=True)
add_rect(slide, Inches(0.8), Inches(4.7), Inches(5.8), Inches(2.2), WHITE)
add_image_safe(slide, 'wandb2.png', Inches(0.95), Inches(4.8), width=Inches(5.5))
add_textbox(slide, Inches(0.8), Inches(6.8), Inches(5.8), Inches(0.3),
            "图6-2  SmolVLA 训练 WandB 日志", font_size=10,
            color=MED_GRAY, alignment=PP_ALIGN.CENTER)

# Right: comparison insight
add_textbox(slide, Inches(7.2), Inches(1.5), Inches(5.5), Inches(0.4),
            "🔑 关键技术：Flow Matching", font_size=20, color=PRIMARY, bold=True)
fm_items = [
    "Flow Matching (流匹配) 是一种生成模型范式",
    "从简单分布 (噪声) 逐步变换到目标分布 (动作)",
    "通过 ODE 求解器迭代去噪生成动作序列",
    "相比离散分类头，天然支持连续多模态输出",
    "pi0 和 SmolVLA 均采用此动作生成方式",
]
add_bullet_textbox(slide, Inches(7.2), Inches(2.0), Inches(5.5), Inches(2.5),
                   fm_items, font_size=13, color=DARK_GRAY)

add_textbox(slide, Inches(7.2), Inches(4.8), Inches(5.5), Inches(0.4),
            "📌 pi0 vs SmolVLA 适用场景", font_size=18, color=ACCENT, bold=True)
compare = [
    "pi0 → 追求最高精度和泛化能力 (推荐)",
    "SmolVLA → 资源受限、实时性要求高",
    "两者都支持多任务语言条件",
    "共享相同的训练数据和配置",
]
add_bullet_textbox(slide, Inches(7.2), Inches(5.2), Inches(5.5), Inches(1.8),
                   compare, font_size=12, color=DARK_GRAY, bullet_char="➤")

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 15: DEPLOYMENT + ACT rollout.gif                                 ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "07 策略部署与闭环控制", "Policy Deployment & Closed-Loop Control")
add_footer_bar(slide)
add_page_number(slide, 15, TOTAL_SLIDES)

add_textbox(slide, Inches(0.8), Inches(1.5), Inches(5.8), Inches(0.4),
            "🔄 闭环部署循环", font_size=22, color=PRIMARY, bold=True)
loop_text = """while not done:
    # 1. 获取观测
    obs_image = render("agentview")       # (256,256,3)
    obs_wrist = render("egocentric")      # (256,256,3)
    obs_state = get_endeffector_pose()    # (6,)

    # 2. 策略推理
    action_chunk = policy.select_action(
        image=obs_image,
        wrist_image=obs_wrist,
        state=obs_state,
        language_instruction=instruction  # VLA
    )  # → (chunk_size, 7)

    # 3. 执行第一步
    target = action_chunk[0]              # (7,)
    execute_via_ik(target[:6], target[6])

    # 4. 步进仿真
    mujoco.mj_step(data, model, nstep=5)

    # 5. 检查成功
    done = env.check_success()"""
add_textbox(slide, Inches(0.8), Inches(2.0), Inches(5.8), Inches(3.5),
            loop_text, font_size=9, color=DARK_GRAY, font_name="Consolas")

# Key techniques
add_textbox(slide, Inches(7.2), Inches(1.5), Inches(5.5), Inches(0.4),
            "🔑 关键部署技术", font_size=22, color=PRIMARY, bold=True)
tech_items = [
    ("Temporal Ensemble (ACT)", "历史预测与新预测指数衰减加权平均 (coeff=0.9)，保证动作平滑连续。"),
    ("Flow Matching (pi0/SmolVLA)", "从噪声通过 ODE 求解器迭代去噪生成目标动作，天然多模态支持。"),
    ("闭环 vs 开环", "闭环：每步重新观测→推理→执行，适应扰动。开环：一次推理全执行，累积误差大。"),
    ("IK 执行", "推理输出关节角度，IK 转换为末端增量执行，确保精确到达目标位姿。"),
]
y_pos = Inches(2.0)
for title, desc in tech_items:
    add_rect(slide, Inches(7.2), y_pos, Inches(5.3), Inches(0.9), WHITE)
    add_textbox(slide, Inches(7.4), y_pos + Inches(0.05), Inches(4.9), Inches(0.2),
                f"▸ {title}", font_size=13, color=PRIMARY, bold=True)
    add_textbox(slide, Inches(7.4), y_pos + Inches(0.28), Inches(4.9), Inches(0.55),
                desc, font_size=10, color=DARK_GRAY)
    y_pos += Inches(0.98)

# ACT rollout image
add_textbox(slide, Inches(0.8), Inches(5.7), Inches(5.8), Inches(0.4),
            "📸 ACT 策略部署效果", font_size=18, color=PRIMARY, bold=True)
add_rect(slide, Inches(0.8), Inches(6.05), Inches(5.8), Inches(0.95), WHITE)
add_image_safe(slide, 'rollout.gif', Inches(0.9), Inches(6.1), width=Inches(5.6))

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 16: MODEL COMPARISON TABLE + rollout2 + rollout3                 ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "07 三种策略模型对比", "Model Comparison: ACT vs pi0 vs SmolVLA")
add_footer_bar(slide)
add_page_number(slide, 16, TOTAL_SLIDES)

# Comparison table
headers = ["维度", "ACT", "pi0", "SmolVLA"]
col_widths = [Inches(2.0), Inches(3.5), Inches(3.5), Inches(3.5)]
col_starts = [Inches(0.5), Inches(2.5), Inches(6.0), Inches(9.5)]
rows = [
    ["模型类型", "CVAE + Transformer", "PaliGemma + Gemma + Flow", "轻量 VLA + Flow Matching"],
    ["视觉编码器", "ResNet-18 (从头训练)", "PaliGemma (SigLIP 预训练)", "轻量视觉编码器 (预训练)"],
    ["语言理解", "❌ 不支持", "✅ Gemma-18L (2B+ 参数)", "✅ 内置语言编码器"],
    ["动作头", "Transformer 解码器", "Flow Matching 扩散头", "Flow Matching 扩散头"],
    ["Chunk Size", "10", "5", "5"],
    ["训练步数", "3,000 (基础)", "20,000 (微调)", "20,000 (微调)"],
    ["预训练", "❌ 从头训练", "✅ lerobot/pi0", "✅ lerobot/smolvla_base"],
    ["参数量", "中等 (~几十M)", "大 (~数B)", "较小 (~几百M)"],
    ["推理速度", "快", "较慢", "快"],
    ["适用场景", "单任务快速原型", "多任务语言条件", "资源受限语言条件"],
]

add_rect(slide, Inches(0.5), Inches(1.5), Inches(12.3), Inches(0.4), PRIMARY)
for j, hdr in enumerate(headers):
    add_textbox(slide, col_starts[j], Inches(1.52), col_widths[j], Inches(0.35),
                hdr, font_size=13, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

y_pos = Inches(1.92)
for i, row in enumerate(rows):
    bg = WHITE if i % 2 == 0 else RGBColor(0xF5, 0xF5, 0xF5)
    add_rect(slide, Inches(0.5), y_pos, Inches(12.3), Inches(0.32), bg)
    for j, cell in enumerate(row):
        fsize = 10 if j > 0 else 11
        fbold = (j == 0)
        fcolor = PRIMARY if j == 0 else DARK_GRAY
        add_textbox(slide, col_starts[j] + Inches(0.1), y_pos + Inches(0.02),
                    Inches(col_widths[j].emu / 914400 - 0.2), Inches(0.28),
                    cell, font_size=fsize, color=fcolor, bold=fbold,
                    alignment=PP_ALIGN.CENTER if j > 0 else PP_ALIGN.LEFT)
    y_pos += Inches(0.33)

# Selection advice
add_textbox(slide, Inches(0.8), Inches(5.2), Inches(11.5), Inches(0.3),
            "📌 选型建议", font_size=16, color=ACCENT, bold=True)
advice = [
    "单任务快速验证 → ACT（训练快、架构简单、无需预训练）",
    "多任务 + 语言指令 → pi0（精度最高、泛化最强）",
    "资源受限 + 语言任务 → SmolVLA（轻量高效、推理快）",
]
add_bullet_textbox(slide, Inches(0.8), Inches(5.45), Inches(11.5), Inches(0.7),
                   advice, font_size=11, color=DARK_GRAY, bullet_char="➤")

# Deployment comparison images: rollout2 (pi0) and rollout3 (SmolVLA)
add_textbox(slide, Inches(0.8), Inches(6.15), Inches(5.5), Inches(0.25),
            "🎬 pi0 部署效果 (rollout2)", font_size=12, color=PRIMARY, bold=True,
            alignment=PP_ALIGN.CENTER)
add_rect(slide, Inches(0.8), Inches(6.35), Inches(5.5), Inches(0.7), WHITE)
add_image_safe(slide, 'rollout2.gif', Inches(0.9), Inches(6.38), width=Inches(5.3))

add_textbox(slide, Inches(6.8), Inches(6.15), Inches(5.5), Inches(0.25),
            "🎬 SmolVLA 部署效果 (rollout3)", font_size=12, color=PRIMARY, bold=True,
            alignment=PP_ALIGN.CENTER)
add_rect(slide, Inches(6.8), Inches(6.35), Inches(5.5), Inches(0.7), WHITE)
add_image_safe(slide, 'rollout3.gif', Inches(6.9), Inches(6.38), width=Inches(5.3))

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 17: EXPERIMENT RESULTS                                           ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "07 实验结果与输出产物", "Experiment Results & Outputs")
add_footer_bar(slide)
add_page_number(slide, 17, TOTAL_SLIDES)

add_textbox(slide, Inches(0.8), Inches(1.5), Inches(5.8), Inches(0.4),
            "📊 实验产物", font_size=22, color=PRIMARY, bold=True)

results_items = [
    ("数据集", "demo_data/ + demo_data_language/\n→ HuggingFace: Jeongeun/omy_pnp_language"),
    ("模型权重", "ckpt/act_y/ (ACT)  +  HuggingFace Hub\n→ Jeongeun/omy_pnp_pi0\n→ Jeongeun/omy_pnp_smolvla"),
    ("可视化", "media/：GIF 动画 + WandB 截图 + 推理截图\nmedia/_snapshots/ 自动生成的帧快照"),
    ("训练日志", "WandB Dashboard：实时 loss 曲线、学习率\n训练结束后保存完整训练曲线"),
    ("实验报告", "机械臂具身智能综合实验报告.docx (自动生成)\n含封面、目录、图表、对比分析"),
]
y_pos = Inches(2.0)
for title, desc in results_items:
    add_rect(slide, Inches(0.8), y_pos, Inches(5.5), Inches(0.85), WHITE)
    add_rect(slide, Inches(0.8), y_pos, Inches(0.08), Inches(0.85), ACCENT)
    add_textbox(slide, Inches(1.1), y_pos + Inches(0.05), Inches(5.0), Inches(0.2),
                f"▸ {title}", font_size=14, color=PRIMARY, bold=True)
    add_textbox(slide, Inches(1.1), y_pos + Inches(0.28), Inches(5.0), Inches(0.55),
                desc, font_size=10, color=DARK_GRAY)
    y_pos += Inches(0.95)

add_textbox(slide, Inches(7.2), Inches(1.5), Inches(5.5), Inches(0.4),
            "📈 评估指标", font_size=22, color=PRIMARY, bold=True)
metrics = [
    ("任务成功率", "各模型完成抓取-放置的比例"),
    ("平均完成时间", "从开始到 check_success() 的时间"),
    ("动作平滑度", "有限差分：速度/加速度/加加速度"),
    ("泛化能力", "训练集未见物体位置 / 颜色组合"),
    ("推理延迟", "单步推理耗时 (ms)"),
]
y_pos = Inches(2.0)
for title, desc in metrics:
    add_rect(slide, Inches(7.2), y_pos, Inches(5.3), Inches(0.52), WHITE)
    add_textbox(slide, Inches(7.4), y_pos + Inches(0.05), Inches(2.0), Inches(0.2),
                title, font_size=13, color=PRIMARY, bold=True)
    add_textbox(slide, Inches(7.4), y_pos + Inches(0.28), Inches(4.9), Inches(0.2),
                desc, font_size=10, color=MED_GRAY)
    y_pos += Inches(0.58)

# Data overview image
add_textbox(slide, Inches(7.2), Inches(5.2), Inches(5.5), Inches(0.4),
            "📸 数据采集回放 (data.gif)", font_size=16, color=PRIMARY, bold=True)
add_rect(slide, Inches(7.2), Inches(5.55), Inches(5.5), Inches(1.45), WHITE)
add_image_safe(slide, 'data.gif', Inches(7.35), Inches(5.6), width=Inches(5.2))

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 18: 8 NOTEBOOKS WORKFLOW + teleop_v2                             ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "08 实验流程总览：8 个 Jupyter Notebook", "Complete Experiment Workflow")
add_footer_bar(slide)
add_page_number(slide, 18, TOTAL_SLIDES)

notebooks = [
    ("1", "数据采集", "1.collect_data.ipynb", "键盘遥操作采集基础任务数据", PRIMARY),
    ("2", "数据可视化", "2.visualize_data.ipynb", "回放并可视化采集的数据", SECONDARY),
    ("3", "ACT 训练", "3.train.ipynb", "训练 Action Chunking Transformer", PRIMARY),
    ("4", "ACT 部署", "4.deploy.ipynb", "部署训练好的 ACT 策略", SECONDARY),
    ("5", "语言数据采集", "5.language_env.ipynb", "遥操作采集语言条件数据", PRIMARY),
    ("6", "语言数据可视化", "6.visualize_data.ipynb", "回放可视化语言数据集", SECONDARY),
    ("7", "pi0 训练&部署", "7.pi0.ipynb", "微调并部署 pi0 VLA 模型", PRIMARY),
    ("8", "SmolVLA 训练&部署", "8.smolvla.ipynb", "微调并部署 SmolVLA 模型", SECONDARY),
]

for i, (num, title, filename, desc, color) in enumerate(notebooks):
    row = i // 4
    col = i % 4
    x = Inches(0.5) + Inches(col * 3.15)
    y = Inches(1.5) + Inches(row * 2.7)

    add_rect(slide, x, y, Inches(2.95), Inches(2.4), WHITE)
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, x + Inches(1.075), y + Inches(0.1),
                                    Inches(0.8), Inches(0.8))
    circle.fill.solid()
    circle.fill.fore_color.rgb = color
    circle.line.fill.background()
    tf = circle.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = num
    p.font.size = Pt(28)
    p.font.color.rgb = WHITE
    p.font.bold = True
    p.font.name = "Microsoft YaHei"
    p.alignment = PP_ALIGN.CENTER

    add_textbox(slide, x + Inches(0.15), y + Inches(1.05), Inches(2.65), Inches(0.3),
                title, font_size=15, color=color, bold=True, alignment=PP_ALIGN.CENTER)
    add_textbox(slide, x + Inches(0.15), y + Inches(1.35), Inches(2.65), Inches(0.3),
                filename, font_size=9, color=MED_GRAY, alignment=PP_ALIGN.CENTER)
    add_textbox(slide, x + Inches(0.15), y + Inches(1.7), Inches(2.65), Inches(0.4),
                desc, font_size=11, color=DARK_GRAY, alignment=PP_ALIGN.CENTER)

add_textbox(slide, Inches(4.5), Inches(2.5), Inches(4.5), Inches(0.3),
            "基础任务 (ACT) Pipeline ▶", font_size=12, color=ACCENT, bold=True,
            alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(4.5), Inches(5.2), Inches(4.5), Inches(0.3),
            "语言条件任务 (VLA) Pipeline ▶", font_size=12, color=ACCENT, bold=True,
            alignment=PP_ALIGN.CENTER)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 19: TELEOP DETAIL + teleop_v2                                    ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, LIGHT_BG)
add_title_bar(slide, "附：遥操作详解与场景对比", "Teleoperation Details & Scene Comparison")
add_footer_bar(slide)
add_page_number(slide, 19, TOTAL_SLIDES)

add_textbox(slide, Inches(0.8), Inches(1.5), Inches(5.8), Inches(0.4),
            "🎮 遥操作控制逻辑", font_size=22, color=PRIMARY, bold=True)
teleop_items = [
    "控制频率: 20Hz (与数据采集帧率同步)",
    "末端控制: 键盘→增量位姿→IK求解→关节角→执行",
    "夹爪控制: Space键切换开/合状态 (二值控制)",
    "自动保存: task_completed 后自动写入 Parquet",
    "重置机制: Z键丢弃当前 episode 恢复到初始状态",
    "覆盖层: 实时显示末端位姿、夹爪状态、任务指令",
]
add_bullet_textbox(slide, Inches(0.8), Inches(2.0), Inches(5.8), Inches(2.8),
                   teleop_items, font_size=13, color=DARK_GRAY)

add_textbox(slide, Inches(7.2), Inches(1.5), Inches(5.5), Inches(0.4),
            "🖼️ 遥操作界面 (teleop_v2)", font_size=20, color=PRIMARY, bold=True)
add_rect(slide, Inches(7.2), Inches(2.0), Inches(5.7), Inches(3.3), WHITE)
add_image_safe(slide, 'teleop_v2.gif', Inches(7.35), Inches(2.1), width=Inches(5.4))
add_textbox(slide, Inches(7.2), Inches(5.2), Inches(5.7), Inches(0.3),
            "图A-1  语言条件场景遥操作界面", font_size=10,
            color=MED_GRAY, alignment=PP_ALIGN.CENTER)

add_textbox(slide, Inches(0.8), Inches(5.2), Inches(5.8), Inches(0.4),
            "🔍 两种场景对比", font_size=20, color=PRIMARY, bold=True)

# Scene comparison table
scene_headers = ["项目", "基础场景", "语言条件场景"]
scene_data = [
    ["物体数量", "1 杯 + 1 盘", "2 杯 (红/蓝) + 1 盘"],
    ["任务指令", "固定 (抓取放置)", "随机 (指定颜色)"],
    ["环境类", "SimpleEnv", "SimpleEnv2"],
    ["数据文件", "example_scene_y.xml", "example_scene_y2.xml"],
    ["数据集", "demo_data/", "demo_data_language/"],
    ["模型支持", "ACT", "ACT / pi0 / SmolVLA"],
]
tbl_left = Inches(0.8)
tbl_widths = [Inches(1.8), Inches(2.0), Inches(2.0)]
tbl_starts = [tbl_left, tbl_left + Inches(1.8), tbl_left + Inches(3.8)]

add_rect(slide, tbl_left, Inches(5.6), Inches(5.8), Inches(0.35), PRIMARY)
for j, hdr in enumerate(scene_headers):
    add_textbox(slide, tbl_starts[j], Inches(5.62), tbl_widths[j], Inches(0.3),
                hdr, font_size=10, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

y = Inches(5.97)
for row in scene_data:
    bg = WHITE if scene_data.index(row) % 2 == 0 else RGBColor(0xF5, 0xF5, 0xF5)
    add_rect(slide, tbl_left, y, Inches(5.8), Inches(0.28), bg)
    for j, cell in enumerate(row):
        add_textbox(slide, tbl_starts[j], y + Inches(0.02), tbl_widths[j], Inches(0.24),
                    cell, font_size=9, color=DARK_GRAY, alignment=PP_ALIGN.CENTER)
    y += Inches(0.29)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SLIDE 20: SUMMARY & NEXT STEPS                                         ║
# ╚══════════════════════════════════════════════════════════════════════════╝
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, PRIMARY)
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(7.5), PRIMARY)
add_rect(slide, Inches(0), Inches(6.8), Inches(13.333), Inches(0.04), ACCENT)

add_textbox(slide, Inches(1.0), Inches(0.5), Inches(11.3), Inches(0.8),
            "🎯 总结与展望", font_size=38, color=WHITE, bold=True,
            alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1.0), Inches(1.2), Inches(11.3), Inches(0.5),
            "Summary & Future Directions", font_size=18,
            color=RGBColor(0xAA, 0xBB, 0xDD), alignment=PP_ALIGN.CENTER)

add_textbox(slide, Inches(1.0), Inches(2.0), Inches(11.3), Inches(0.4),
            "📌 关键收获", font_size=24, color=ACCENT, bold=True)
takeaways = [
    "✅ 完整掌握了从环境搭建→数据采集→模型训练→策略部署的端到端流程",
    "✅ 实践了三种主流模仿学习算法：ACT (行为克隆)、pi0 和 SmolVLA (VLA)",
    "✅ 理解了动作分块 (Action Chunking)、时间集成、Flow Matching 等关键技术",
    "✅ 体验了 VLA 模型通过自然语言指令实现多任务控制的强大能力",
    "✅ 熟悉了 HuggingFace LeRobot 生态系统和 MuJoCo 物理仿真平台",
]
add_bullet_textbox(slide, Inches(1.0), Inches(2.5), Inches(11.3), Inches(2.0),
                   takeaways, font_size=13, color=WHITE, bullet_char="✓")

add_textbox(slide, Inches(1.0), Inches(4.5), Inches(11.3), Inches(0.4),
            "🚀 后续方向", font_size=24, color=ACCENT, bold=True)
future = [
    "迁移到真实 ROBOTIS OMY 硬件平台 (Sim-to-Real Transfer)",
    "增加更多任务类别：堆叠、插入、推动等复杂操作",
    "引入触觉传感器 (Tactile Sensing) 作为额外模态",
    "探索扩散策略 (Diffusion Policy) 等更先进算法",
    "集成 ROS 2 实现与机器人操作系统的互通",
    "扩展多机器人协作任务的模仿学习",
]
add_bullet_textbox(slide, Inches(1.0), Inches(5.0), Inches(11.3), Inches(1.6),
                   future, font_size=13, color=RGBColor(0xDD, 0xDD, 0xEE), bullet_char="▸")

add_textbox(slide, Inches(1.0), Inches(6.85), Inches(11.3), Inches(0.3),
            "🔗 HuggingFace: Jeongeun/omy_pnp_pi0 | Jeongeun/omy_pnp_smolvla  |  Dataset: Jeongeun/omy_pnp_language  |  GitHub: lerobot-mujoco-tutorial",
            font_size=11, color=RGBColor(0x88, 0x99, 0xBB), alignment=PP_ALIGN.CENTER)

# ═══════════════════════════════════════════════════════════════════════════
# SAVE
# ═══════════════════════════════════════════════════════════════════════════
output_path = os.path.join(BASE_DIR, "机械臂具身智能综合实验.pptx")
prs.save(output_path)
print(f"PPT saved to: {output_path}")
print(f"Total slides: {len(prs.slides)}")
print(f"Images embedded from: {MEDIA_DIR}")
