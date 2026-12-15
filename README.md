# Video Review Assistant

A Python desktop application for Excel-based video review workflows, built with Tkinter and openpyxl. It helps reviewers open video links, record decisions and rejection reasons, save results back to the workbook, and resume from the next unreviewed item.

![视频审核助手主界面，显示审核进度、通过率及当前作品信息](docs/screenshots/overview.png)

*Sample data · 示例数据 — 75 of 120 videos approved (62.5%). [查看不通过原因列表](docs/screenshots/reasons.png)*

## What I built

- Designed a review interface that reads spreadsheet rows and opens the corresponding video links in a browser.
- Streamlined the rejection path: choosing a reason records the decision, saves the workbook, and advances to the next item in one flow.
- Added automatic save, detection of previously reviewed rows, and support for Excel hyperlink formulas to make long review sessions more reliable.

**Tech:** Python, Tkinter, openpyxl.  
**Context:** Developed during a Python automation internship for a real content-review workflow. This public repository demonstrates the application; it does not include company review data.

## Run locally

Install `openpyxl` (version 3.0.10 or later, below 3.2) and run `python3 review_excel_gui.py`. Use a copy of your workbook for testing: the application writes review results back to the selected Excel file. See the Chinese documentation below for the expected columns and full workflow.

---

# 视频审核助手

一个面向 macOS 的桌面视频审核工具，支持 Excel 批量审核、自动保存和通过率统计。

一个基于 **Python + Tkinter + openpyxl** 的轻量级人工视频审核工具，支持从 Excel 批量加载视频链接，并快速进行审核标记。

---

## ✨ 项目特点

* 🖥️ 纯 Tkinter 实现，无需额外 GUI 框架（跨平台：macOS / Windows）
* 📊 支持 Excel 批量审核（自动识别列）
* 🔗 自动打开视频链接（浏览器）
* ⚡ 高效操作流：

  * 点击“审核通过”即可完成
  * **选择“不通过原因”即可自动判定并跳转下一条（核心优化）**
* 💾 每条审核后自动保存（支持断点续跑）
* ⏭️ 自动跳过已审核记录
* 🧠 智能解析 Excel 超链接（含 HYPERLINK）
* 📈 显示审核通过率：审核通过数 ÷ 总记录数

---

## 🚀 功能说明

### 核心流程

1. 选择 Excel 文件
2. 加载数据
3. 自动定位未审核记录
4. 打开视频链接
5. 执行审核：

| 操作      | 行为             |
| ------- | -------------- |
| ✅ 审核通过  | 点击按钮           |
| ❌ 审核不通过 | **选择原因（自动提交）** |
| ⏭️ 跳过   | 手动跳过           |

---

### ⭐ 核心亮点（高效审核）

> 选择“不通过原因” = 自动完成审核 + 保存 + 跳下一条

👉 无需再点击“审核不通过”按钮
👉 审核效率提升明显（适合大批量处理）

---

## 📂 Excel 格式要求

支持自动识别以下列（无需严格匹配名称）：

| 字段   | 示例          |
| ---- | ----------- |
| 视频ID | 视频ID        |
| 视频链接 | 视频链接 / 投稿链接 |
| 平台   | 平台          |
| 审核结果 | 审核结果        |
| 原因   | 原因          |

### 必填列：

* 视频链接
* 审核结果
* 原因

---

## 🛠️ macOS 软件版

应用名称：**视频审核助手**。图标以电影胶片丝带和勾形构成，使用紫蓝、珊瑚与薄荷绿配色；输入框和内容分区采用更明显的圆角设计。

在项目目录运行：

```bash
./macos/build_app.sh
```

生成的应用位于：

```text
dist/视频审核助手.app
```

双击即可打开，也可以从 Finder 拖到“应用程序”文件夹。当前本机版使用 `/opt/anaconda3/envs/video-review` 中的 Python 运行时；换到另一台 Mac 前，需要同时调整 macos/build_app.sh 和 macos/launcher.m 中的 Python 3.11 环境路径并重新构建。

## 🛠️ 源码运行

### 1️⃣ 安装依赖

```bash
pip install -r requirements.txt
```

（Tkinter 为 Python 内置，一般无需安装）

如果缺少 `openpyxl`，程序仍可打开界面，但加载 Excel 前需先安装依赖。

---

### 2️⃣ 运行程序

```bash
python3 review_excel_gui.py
```

---

## 🧭 使用说明

### 1. 选择文件

点击：

```
选择文件 → 开始审核
```

---

### 2. 审核流程

#### ✅ 审核通过

点击：

```
审核通过
```

---

#### ❌ 审核不通过（推荐方式）

在右侧点击“选择原因…”展开列表，长文字会自动换行。按 Esc 或点击“取消”可返回。

![选择不通过原因时，左侧仍可查看当前作品，右侧显示可滚动的原因列表](docs/screenshots/reasons.png)

```
选择原因 → 自动保存 → 自动跳转下一条
```

---

#### ⏭️ 跳过

```
跳过当前行
```

---

## ⚙️ 可选配置

| 选项     | 说明           |
| ------ | ------------ |
| 跳过已审核行 | 断点续跑         |
| 自动打开链接 | 进入新记录自动打开浏览器 |
| 起始行    | 指定从哪一行开始     |

---

## 🧠 设计细节

### ✔ 自动保存机制

每次审核后立即写回 Excel，避免数据丢失

### ✔ 防误触机制

* 加载数据时不会触发自动审核
* 仅用户选择原因时才触发

### ✔ UI 优化

* 增加总记录、已审核、通过、不通过和通过率统计卡片
* 通过率按“审核通过数 ÷ 总记录数”计算，显示为百分比
* 加载表格和每次保存后自动刷新统计
* 使用 macOS 风格的圆角分区、圆角输入框、清晰层级和高对比按钮文字
* 自动刷新后再打开浏览器（避免 UI 卡顿）

---

## ⚠️ 注意事项

* 程序会**直接覆盖原 Excel 文件**
* 请确保 Excel 文件未被占用（关闭 Excel/WPS）
* 不通过原因必须从列表中选择

---

## 📈 后续可扩展（TODO）

* ⌨️ 快捷键支持（1=通过 / 2=不通过）
* 🔄 批量预加载视频
* 🌐 多线程优化浏览器打开
* 🧾 审核日志导出

---

## 📄 License

MIT License

---

## 🙌 致谢

基于 Python 标准库 + openpyxl 实现，适用于轻量级审核场景。

---

## ⭐ 如果对你有帮助

欢迎点个 Star ⭐！
