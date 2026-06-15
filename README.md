# LeRobot × MuJoCo 机器人模仿学习教程

基于 [MuJoCo](https://mujoco.org/) 物理仿真引擎和 HuggingFace [LeRobot](https://github.com/huggingface/lerobot) 框架的**端到端视觉-语言-动作（VLA）模型训练教程**。本项目在仿真环境中完整演示了从遥操作采集数据、到训练策略、再到部署 rollout 的全流程。

> **任务目标**：控制 6 自由度 ROBOTIS Open Manipulator Y (OMY) 机械臂，将杯子拿起并放到盘子上。

---

## 目录

- [环境与硬件要求](#环境与硬件要求)
- [安装指南](#安装指南)
- [项目结构](#项目结构)
- [环境说明](#环境说明)
- [教程流程](#教程流程)
  - [1. 采集演示数据](#1-采集演示数据)
  - [2. 回放与可视化](#2-回放与可视化)
  - [3. 训练 ACT 策略](#3-训练-act-策略)
  - [4. 部署 ACT 策略](#4-部署-act-策略)
  - [5-6. 语言条件环境](#5-6-语言条件环境)
  - [7. 训练与部署 pi0](#7-训练与部署-pi0)
  - [8. 训练与部署 SmolVLA](#8-训练与部署-smolvla)
- [三种策略对比](#三种策略对比)
- [模型与数据集](#模型与数据集)
- [自动报告生成](#自动报告生成)
- [常见问题](#常见问题)
- [致谢](#致谢)

---

## 环境与硬件要求

| 项目 | 要求 |
|------|------|
| Python | 3.10（推荐） |
| MuJoCo | **3.1.6**（必须为此版本） |
| PyTorch | 2.6.0（CUDA 12.4） |
| GPU | 训练推荐 NVIDIA GPU（ACT 约需 4-6 GB 显存，pi0/SmolVLA 建议 16 GB+） |
| 操作系统 | Linux / Windows / macOS 均可 |

---

## 安装指南

### 1. 克隆仓库并安装依赖

```bash
# 安装 MuJoCo 和 LeRobot 等所有依赖
pip install -r requirements.txt
```

> ⚠️ **注意**：请勿使用 `pip install lerobot` 安装 LeRobot，这会导致版本不兼容错误。本项目通过 `requirements.txt` 指定了特定的 Git 提交版本。

### 2. 解压素材文件

```bash
cd asset/objaverse
unzip plate_11.zip
```

### 3. 验证安装

```bash
python -c "import mujoco; print(mujoco.__version__)"  # 应输出 3.1.6
python -c "import lerobot; print('OK')"
```

---

## 项目结构

```
lerobot-mujoco-tutorial-master/
│
├── 1.collect_data.ipynb          # 基础环境：键盘遥操作采集数据
├── 2.visualize_data.ipynb        # 基础环境：回放采集的数据
├── 3.train.ipynb                 # ACT 策略训练
├── 4.deploy.ipynb                # ACT 策略部署（仿真 rollout）
├── 5.language_env.ipynb          # 语言条件环境：采集数据
├── 6.visualize_data.ipynb        # 语言条件环境：回放数据
├── 7.pi0.ipynb                   # pi0 策略训练与部署
├── 8.smolvla.ipynb               # SmolVLA 策略训练与部署
│
├── train_model.py                # 统一训练脚本（支持 pi0 / SmolVLA）
├── pi0_omy.yaml                  # pi0 训练超参数配置
├── smolvla_omy.yaml              # SmolVLA 训练超参数配置
│
├── generate_report.py            # 自动生成 Word 实验报告
├── generate_ppt.py               # 自动生成 PPT 演示文稿
│
├── mujoco_env/                   # MuJoCo 仿真环境 Python 包
│   ├── __init__.py               # 导出 MuJoCoParserClass
│   ├── mujoco_parser.py          # 核心：MuJoCo 解析器、渲染器、状态管理
│   ├── y_env.py                  # 基础环境：单杯子 + 盘子
│   ├── y_env2.py                 # 语言条件环境：双杯子（红/蓝）+ 盘子
│   ├── ik.py                     # 逆运动学求解器（增广雅可比 + 阻尼最小二乘）
│   ├── utils.py                  # 工具函数：采样、变换、图像叠加、计时
│   └── transforms.py             # 刚体变换数学库：旋转矩阵、四元数、欧拉角
│
├── asset/                        # 仿真素材
│   ├── example_scene_y.xml       # 基础场景 XML
│   ├── example_scene_y2.xml      # 语言条件场景 XML
│   ├── robotis_omy/              # ROBOTIS OMY 机器人模型
│   │   ├── omy.xml               # 机器人 URDF 等效模型
│   │   └── assets/               # 13 个 STL 网格文件
│   ├── objaverse/                # Objaverse 物体素材
│   │   ├── mug_5/                # 红色杯子（视觉 + 碰撞网格）
│   │   ├── mug_6/                # 蓝色杯子
│   │   └── plate_11.zip          # 盘子（需解压）
│   └── tabletop/                 # 桌面与相机模型
│
├── media/                        # 文档图片与 GIF
├── demo_data/                    # 基础任务数据集输出目录
├── demo_data_language/           # 语言条件任务数据集输出目录
├── demo_data_example/            # 示例数据集
└── ckpt/                         # 模型检查点输出目录
```

---

## 环境说明

### 机器人

**ROBOTIS Open Manipulator Y (OMY)**——6 自由度串联机械臂，配备平行夹爪。

- 动作空间：6 个关节角度 + 1 个夹爪开合（共 7 维）
- 观察空间：256×256×3 RGB 图像（主视角 + 腕部视角）
- 控制方式：逆运动学（增广雅可比 + 阻尼最小二乘）将末端执行器目标位姿转为关节角度

### 基础环境 (`example_scene_y.xml`)

- 1 个红色杯子 + 1 个盘子
- 任务：将杯子拿起并放到盘子上
- 成功判定：杯子在盘子 0.1 m 范围内、夹爪已打开、末端位于杯子上方 0.9 m 以上

### 语言条件环境 (`example_scene_y2.xml`)

- 2 个杯子（红色 `mug_5` + 蓝色 `mug_6`）+ 1 个盘子
- 随机语言指令：如 "Put the red mug on the plate" / "Place the blue mug on the plate"
- 物体位置随机化，训练策略理解自然语言指令

---

## 教程流程

### 1. 采集演示数据

**运行**：[1.collect_data.ipynb](1.collect_data.ipynb)

启动 MuJoCo 交互式视窗，通过键盘遥操作控制机械臂完成任务，采集演示数据。

#### 键盘映射

| 按键 | 功能 |
|------|------|
| W / A / S / D | 末端在 XY 平面移动 |
| R / F | 末端在 Z 轴升降 |
| Q / E | 末端倾斜（tilt） |
| ↑ / ↓ / ← / → | 末端其余姿态调整 |
| 空格键 | 切换夹爪开/合 |
| Z | 重置场景（丢弃当前 episode） |

#### 视窗叠加画面说明

| 位置 | 画面内容 |
|------|----------|
| 右上 | 主视角（Agent View） |
| 右下 | 自主视角（Egocentric View） |
| 左上 | 左侧视角 |
| 左下 | 俯视视角 |

#### 数据集格式

采集的数据以 LeRobot 格式存储在 `./demo_data` 目录下：

```
demo_data/
├── data/
│   └── chunk-000/
│       ├── episode_000000.parquet
│       └── ...
└── meta/
    ├── episodes.jsonl
    ├── info.json
    ├── stats.json
    └── tasks.jsonl
```

每条数据包含：

| 字段 | 类型 | 形状 | 说明 |
|------|------|------|------|
| `observation.image` | image | (256, 256, 3) | 主相机 RGB 图像 |
| `observation.wrist_image` | image | (256, 256, 3) | 腕部相机 RGB 图像 |
| `observation.state` | float32 | (6,) | 末端位姿 (x, y, z, roll, pitch, yaw) |
| `action` | float32 | (7,) | 6 个关节角度 + 1 个夹爪命令 |
| `obj_init` | float32 | (6,) | 物体初始位姿（仅记录，不用于训练） |

> 为方便起见，仓库中已包含一份 [示例数据](./demo_data_example/)。

---

### 2. 回放与可视化

**运行**：[2.visualize_data.ipynb](2.visualize_data.ipynb)

在仿真环境中回放采集的动作序列，对比数据集中的真实图像（右上/右下叠加画面）与仿真重建画面。用于检查数据质量。

---

### 3. 训练 ACT 策略

**运行**：[3.train.ipynb](3.train.ipynb)

**预计耗时**：30-60 分钟（GPU）

训练 Action Chunking Transformer（ACT）模型，这是一种基于 CVAE + Transformer 的模仿学习策略。

| 参数 | 值 |
|------|----|
| `chunk_size` | 10 |
| 模型架构 | CVAE Encoder + Transformer Decoder |
| 训练设备 | CUDA GPU |

训练完成后，检查点保存在 `./ckpt/act_y/` 目录下。

---

### 4. 部署 ACT 策略

**运行**：[4.deploy.ipynb](4.deploy.ipynb)

在仿真环境中加载训练好的 ACT 检查点，运行闭环策略 rollout（推理 + 执行）。

> 如果没有 GPU 训练模型，可以从 [Google Drive](https://drive.google.com/drive/folders/1UqxqUgGPKU04DkpQqSWNgfYMhlvaiZsp?usp=sharing) 下载预训练检查点。

---

### 5-6. 语言条件环境

- **[5.language_env.ipynb](5.language_env.ipynb)**：在语言条件环境下采集数据。屏幕上方会显示当前语言指令，操作方式与基础环境相同。
- **[6.visualize_data.ipynb](6.visualize_data.ipynb)**：回放采集的语言条件数据。

数据集保存在 `./demo_data_language/` 目录下。

---

### 7. 训练与部署 pi0

**pi0** 是 LeRobot 的大规模预训练 VLA 模型（基于 PaliGemma + Gemma + Flow Matching）。

#### 训练

使用统一训练脚本和 YAML 配置文件：

```bash
python train_model.py --config_path pi0_omy.yaml
```

#### 配置文件说明 (`pi0_omy.yaml`)

```yaml
dataset:
  repo_id: omy_pnp_language
  root: ./demo_data_language
policy:
  type: pi0
  chunk_size: 5
  n_action_steps: 5

output_dir: ./ckpt/pi0_omy
batch_size: 16
steps: 20000
save_freq: 10000

wandb:
  enable: true
  project: pi0_omy
```

#### 部署

**运行**：[7.pi0.ipynb](7.pi0.ipynb) ——加载微调后的 pi0 模型，在仿真中执行闭环推理。

---

### 8. 训练与部署 SmolVLA

**SmolVLA** 是轻量级 VLA 模型，同样采用 Flow Matching 架构，适合资源受限场景。

#### 训练

```bash
python train_model.py --config_path smolvla_omy.yaml
```

#### 配置文件说明 (`smolvla_omy.yaml`)

```yaml
dataset:
  repo_id: omy_pnp_language
  root: ./demo_data_language
policy:
  type: smolvla
  chunk_size: 5
  n_action_steps: 5

output_dir: ./ckpt/smolvla_omy
batch_size: 16
steps: 20000
save_freq: 10000

wandb:
  enable: true
  project: smolvla_omy
```

#### 部署

**运行**：[8.smolvla.ipynb](8.smolvla.ipynb)

---

## 三种策略对比

| 特性 | ACT | pi0 | SmolVLA |
|------|-----|-----|---------|
| 架构 | CVAE + Transformer | PaliGemma + Gemma + Flow Matching | 轻量 VLA + Flow Matching |
| 训练方式 | 从零训练 | 微调预训练模型 | 微调预训练模型 |
| 语言条件 | 不支持 | ✅ 支持 | ✅ 支持 |
| 显存需求 | ~4-6 GB | ~16 GB+ | ~8-12 GB |
| 训练耗时 | 30-60 分钟 | 1-2 小时（20k steps） | 1-2 小时（20k steps） |
| 适用场景 | 固定任务入门 | 复杂任务、泛化 | 资源受限、快速微调 |

---

## 模型与数据集

| 模型 🤗 | 数据集 🤗 |
|---------|----------|
| [pi0 微调模型](https://huggingface.co/Jeongeun/omy_pnp_pi0) | [语言条件数据集](https://huggingface.co/datasets/Jeongeun/omy_pnp_language) |
| [SmolVLA 微调模型](https://huggingface.co/Jeongeun/omy_pnp_smolvla) | 同上 |

---

## 自动报告生成

本项目配备了两个自动化文档生成脚本，方便撰写实验报告和演示：

- **`generate_report.py`** — 生成中文 Word（.docx）实验报告，包含封面、目录、图表、参考文献，共 6 章完整结构
- **`generate_ppt.py`** — 生成中文 PowerPoint（.pptx）演示文稿，20 页幻灯片，含架构图、对比表格和策略选择建议

运行方式：

```bash
python generate_report.py
python generate_ppt.py
```

---

## 常见问题

### PicklingError: Can't pickle <function <lambda> ...>

训练 ACT 时如果遇到此错误，将 DataLoader 的 `num_workers` 设置为 0：

```python
dataloader = torch.utils.data.DataLoader(
    dataset,
    num_workers=0,  # 将原来的 4 改为 0
    batch_size=64,
    shuffle=True,
    pin_memory=device.type != "cpu",
    drop_last=True,
)
```

### MuJoCo 版本不对

本项目严格要求 MuJoCo 3.1.6。可以通过以下命令检查和安装：

```bash
pip show mujoco
pip install mujoco==3.1.6
```

### LeRobot 导入错误

请勿使用 `pip install lerobot`。确保按照 `requirements.txt` 从 GitHub 特定提交安装：

```bash
pip install git+https://github.com/huggingface/lerobot.git@10b7b3532543b4adfb65760f02a49b4c537afde7#egg=lerobot
```

---

## 致谢

- ROBOTIS OMY 机械臂模型来自 [robotis_mujoco_menagerie](https://github.com/ROBOTIS-GIT/robotis_mujoco_menagerie)
- MuJoCo 解析器类（`mujoco_parser.py`）修改自 [yet-another-mujoco-tutorial](https://github.com/sjchoi86/yet-another-mujoco-tutorial-v3)
- 教程流程参考 [LeRobot 官方示例](https://github.com/huggingface/lerobot/tree/main/examples)
- 杯子和盘子等素材来自 [Objaverse](https://objaverse.allenai.org/)
