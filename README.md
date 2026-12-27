# AutoCAD Skill (`autocad-skill`)

**中文** | [English](./README_EN.md)

[![CI](https://github.com/AetherJie/autocad-skill/actions/workflows/ci.yml/badge.svg)](https://github.com/AetherJie/autocad-skill/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)

面向 **Windows COM (`pywin32`)** 的实时 CAD 自动化 Agent Skill，让 AI 助手直接控制正在运行的 **AutoCAD / 中望 CAD（ZWCAD）/ 浩辰 CAD（GstarCAD）** 完成二维绘图、图层管理、图元查询统计、块与 BOM 提取、PDF 导出及批量执行。

> 兼容 `npx skills add`（Claude Code / Cursor / Codex 等）及 Antigravity 插件（根目录附带 `plugin.json`）。

## ✨ 核心特性

- **二维绘图**：直线、轻量多段线、矩形、圆、圆弧（角度自动转弧度）、单行/多行文字、填充（Hatch）、标注（对齐/线性/旋转/半径/直径）。
- **图层与属性管理**：列出、创建/确保存在、切换当前图层、修改开关/冻结/锁定/颜色/线型/线宽（内置禁止冻结当前图层保护）；支持按图层/类型/句柄/文本批量修改、移动、复制、缩放、旋转、改字、删除。
- **查询与数据统计**：筛选图元并返回结构化 JSON（数量、总长度、总面积、类型与图层分布），支持导出 UTF-8-SIG CSV（Excel 直接打开不乱码）。
- **图块与文档控制**：列出/插入图块、读写块属性、提取图块 BOM 并导出 CSV；文档信息/列表/新建/打开/保存/另存为/关闭/缩放/重生成/导出 PDF；支持 `SendCommand`。
- **工程可靠性**：
  - 自动探测 `AutoCAD.Application`、`ZWCAD.Application`、`GCAD.Application`、`GstarCAD.Application`，并支持 `--progid` 指定。
  - `com_retry` 指数退避重试，自动处理 CAD 忙碌导致的 `RPC_E_CALL_REJECTED`。
  - 默认包裹 `StartUndoMark` / `EndUndoMark`，一次 `Ctrl+Z` 即可撤销整批修改。
  - `batch` JSON 批处理支持 `"$0"` 或自定义 `"$id"` 引用前序图元句柄。

## 🧩 支持的 CAD 软件

| 软件 | 默认探测 ProgID |
| :--- | :--- |
| Autodesk AutoCAD | `AutoCAD.Application` |
| 中望 CAD (ZWCAD) | `ZWCAD.Application` |
| 浩辰 CAD (GstarCAD) | `GCAD.Application` / `GstarCAD.Application` |

## 📦 安装

### 1. 安装 Skill 到 AI 工具

使用 `skills` CLI（支持 Claude Code、Cursor、Codex 等）：

```bash
npx skills add AetherJie/autocad-skill
```

或手动克隆到工作区（如 Antigravity 的 `.agents/skills/`）：

```bash
git clone https://github.com/AetherJie/autocad-skill.git
# 将 skills/autocad 复制到你的 .agents/skills/autocad
```

Antigravity 插件模式：本仓库根目录包含 `plugin.json`，可直接作为插件安装。

### 2. 安装 Windows Python 依赖

> 要求：Windows 系统，64 位 Python 3.9+（需与 CAD 位数一致）。

```powershell
pip install -r skills/autocad/scripts/requirements.txt
```

## 🚀 快速使用

所有 CLI 输出均为标准 JSON（`{"ok": true, "data": ...}`）：

```powershell
# 1. 检测当前连接的 CAD 与活动图纸
python skills/autocad/scripts/acad_cli.py doc info --pretty

# 2. 指定连接中望 CAD
python skills/autocad/scripts/acad_cli.py --progid ZWCAD.Application doc info

# 3. 单步撤销组批量绘制示例户型图
python skills/autocad/scripts/acad_cli.py batch --file skills/autocad/examples/floor_plan_batch.json --pretty

# 4. 查询图层图元并导出 CSV
python skills/autocad/scripts/acad_cli.py query --layer A-WALL --csv walls.csv

# 5. 统计图元数量 / 总长度 / 总面积
python skills/autocad/scripts/acad_cli.py stats --pretty

# 6. 提取图块 BOM
python skills/autocad/scripts/acad_cli.py block bom --csv bom.csv

# 7. 导出 PDF
python skills/autocad/scripts/acad_cli.py doc export-pdf --output drawing.pdf
```

更多命令与 `batch` JSON 规范见 [skills/autocad/references/commands.md](./skills/autocad/references/commands.md)，常见 COM 排坑见 [skills/autocad/references/com-pitfalls.md](./skills/autocad/references/com-pitfalls.md)。

## 📁 仓库结构

```text
autocad-skill/
├── plugin.json                         # Antigravity 插件清单
├── README.md                           # 中文说明
├── README_EN.md                        # English README
├── LICENSE                             # MIT 协议
├── .github/workflows/ci.yml            # GitHub Actions (Ubuntu + Windows)
├── tests/
│   └── test_autocad_skill.py           # 纯 Mock 单元测试（无需安装 CAD）
└── skills/
    └── autocad/
        ├── SKILL.md                    # Skill 主说明（英文，跨模型触发最稳定）
        ├── scripts/
        │   ├── __init__.py
        │   ├── requirements.txt        # pywin32>=306 (仅 Windows)
        │   ├── autocad_com.py          # COM 连接、重试、VARIANT、UndoMark
        │   ├── acad_ops.py             # 高层绘图/图层/查询/修改/块/文档/批处理
        │   └── acad_cli.py             # 统一 JSON 输出命令行工具
        ├── references/
        │   ├── commands.md             # 完整 CLI 与 batch JSON 文档
        │   └── com-pitfalls.md         # Windows COM 常见问题与 ACI 色表
        └── examples/
            ├── floor_plan_batch.json   # 示例批量绘图 JSON
            └── custom_script.py        # Python 直接调用示例
```

## 🧪 本地运行单元测试

测试使用内存 Mock 对象，不依赖安装 AutoCAD 或 `pywin32`（Linux / macOS / Windows 均可运行）：

```bash
python -m unittest discover -s tests -v
```

## 📄 License

[MIT](./LICENSE) © 2026 AetherJie
