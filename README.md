# pptx-compare-skill (`/compare`)

[English Documentation](./README_EN.md) | 简体中文

[![License: MIT](https://img.shields.io/badge/License-MIT-00999B.svg)](./LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-%2Fcompare-C00000.svg)](./SKILL.md)

一个专为 **AI 改 PPT 审校验收**打造的 **AI Agent Skill（`/compare`）+ 独立命令行工具**：自动将 2 份或 3 份 PowerPoint（`.pptx`）渲染并生成为**单文件离线 HTML 左右分屏红框对比页**，无需安装任何桌面软件，双击浏览器即可 2 分钟扫清每一处改动。

---

## 为什么做这个工具？（解决什么痛点）

日常工作里越来越多人在用 AI（Antigravity / Claude Code / Codex 等）改 PPT，但一旦材料超过十几页，很快就会卡在**“改完不敢直接交”**这四个真实痛点上：

1. **改完不知道 AI 到底动了哪儿**：三四十页的方案或培训手册，AI 回复“已按要求修改完成”，但你根本不知道它除了你让改的那几页，有没有顺手改了别的地方。两个窗口来回切着肉眼找茬，比自己改还累。
2. **怕 AI 暗改原意，也怕样式/配色偷偷跑偏**：AI 经常“好心润色”把原本不能动的口径、时间、数字改歪；或者重绘后把原版黑色字变成彩色、把加粗高亮丢了。只看文字对比发现不了样式漂移，只看截图又容易漏掉一两个字的暗改。
3. **改到 V3 / V4 时，“本轮验收”和“初版复核”两头都要看**：多轮迭代后，既要盯着**这一轮比上一轮改对没有、有没有误删页**，又要拉通看**相比初版累计动了哪些地方**，传统单向对比工具很难一键兼顾。
4. **发给同事或领导核对改动极难沟通**：直接甩两个 `.pptx` 让人自己找差异基本没人有耐心看；把大段修改批注硬塞进 PPT，又会把好不容易排好的版面弄乱。

**`/compare` 就是为了打通“AI 改 PPT → 放心交付”的最后一公里：**
跑完改稿顺手敲一句 `/compare`，直接吐出**一个可离线双击打开的 HTML 对比页**——顶部一键切换「对比上一轮 / 对比初版」，左侧原图右侧新图直接框出 `变动1 / 变动2`，下方同步给出 Word 修订风格的红删绿增逐字明细，连**仅换图/改字色**和**被删掉的旧页**都会自动标出来。**40 多页 PPT 2 分钟验完，改没改歪一眼见底。**

---

## 效果预览（完全脱敏虚构演示样例）

> 以下截图均由本仓库自带的 `scripts/make_demo_decks.py`（虚构 Q3 产品路线图 V1 / V2 / V3）直接跑出并由真实浏览器截取。

### 1. 默认视图「对比上一轮」：红框精准框选表格单元格 + 逐字红删绿增联动
顶部显示「对比上一轮 / 对比初版」一键切换栏与页码跳转条；图上 `变动1 / 变动2 / 变动3` 与下方逐字对比一一对应，悬停或点击即可高亮聚焦：

![对比上一轮：红框定位与红删绿增逐字联动](./docs/preview_diff_boxes.png)

### 2. 一键切换「对比初版」：瞬间拉通核对多轮累计改动
点击右上角 **`对比初版（初版 V1）`**，左图、红框序号、底部 7 处累计变动瞬间全量同步切换，无需重新生成报告：

![一键切换对比初版：多轮累计改动一览](./docs/preview_base_switch.png)

### 3. 自动捕捉「仅样式/图片变化」与「已删除页」
- **仅样式/图片变化（紫色标）**：文字一字未改、但配色或底色变化时，像素级感知自动提醒，避免 AI 暗改风格漏检；
- **已删除页（深红标）**：旧版被删页面自动在原位置保留对照卡片，防止 AI 改稿时误删重要页面。

![仅样式/图片变化像素感知与已删除页卡片](./docs/preview_style_and_deleted.png)

---

## 核心特性

- **双基线一键切换（三版联动）**
  - 同时传入「初版 + 上一轮 + 新版」时，顶部提供 **`[ 对比上一轮 ]`** ｜ **`[ 对比初版 ]`** 一键切换按钮（默认聚焦「对比上一轮」看本轮新改内容，点一下切回「对比初版」看累计全貌）。
  - 仅传入 2 份文件时自动隐藏切换栏，直出「对比初版」。
  - 切换基线时，左侧高清页面图、图上红框与序号、已删除页卡片、顶部各分类计数、页码跳转条、下方红删绿增明细**全部实时同步切换**。
- **图上精准红框 + 逐字对比 1 对 1 联动**
  - 从 PPTX 底层 XML 实测提取位置与文字，精准定位 **表格单元格（原生支持合并单元格 `is_spanned`）**、**DrawingML 组合图形（递归组变换投影）**、**多行大文本框（动态字号/行距段落切分）**、**嵌入 OLE 附件对象**。
  - 图上红色虚线框标注 `变动1 / 变动2 / 新增k / 删除k`，与下方 Word 修订风格「<del>红底删除线</del> / <ins>绿底加粗</ins>」明细一一对应，支持**悬停高亮、点击滚动定位、一键开关红框、带红框高清放大 Lightbox**。
- **无计划自动跨页对齐（支持增删页）**
  - 内置保序动态规划（Order-Preserving DP）跨页对齐算法，任意两份 PPTX 即使中间插入新页或删掉旧页，无需任何映射文件也能准确配对。
  - **已删除页不漏审**：旧版被删掉的页面会自动在原相对位置生成「已删除页」卡片（左图展示旧页、右图提示“本版已删除”），支持顶部筛选。
- **像素级「仅样式/图片变化」感知**
  - 对文字 0 改动但字体颜色、截图、背景或版式发生变化的页面，通过降采样 RGB 像素差异检测自动归类为「仅样式/图片变化」页（可单独筛选核对，同时不乱画错位文字红框）。
- **单文件轻量化 + 渲染磁盘缓存**
  - 所有页面图片按内容 SHA1 哈希去重后统一存入 `IMG_POOL`，三版之间相同的页面仅内嵌 1 份 Base64 JPEG，45 页三版单文件通常仅 ~9–13 MB。
  - 按 PPTX 内容 MD5 自动缓存渲染 PNG，反复对比同一初版秒级完成。

---

## 环境依赖

- **Python 3.10+**
- **LibreOffice**（用于将 `.pptx` 无头转 PDF，支持 Windows / macOS / Linux；也可通过环境变量 `LIBREOFFICE_PATH` 指定路径，或通过 `--render-script` 对接自定义渲染脚本）
- Python 依赖包：

```bash
pip install -r requirements.txt
```

依赖清单：`python-pptx`、`Pillow`、`numpy`、`PyMuPDF`。

---

## 安装为 AI Agent Skill（`/compare`）

本仓库根目录即符合标准的 Agent Skill 结构（包含 `SKILL.md` 与 `scripts/compare_pptx.py`），可直接安装到 **Antigravity (`agy`)**、**Claude Code** 或 **Codex** 等支持 `SKILL.md` 规范的 Agent 中：

### 1. Antigravity CLI / App（支持 `/compare` 斜杠命令）

**项目级安装**（仅当前项目生效）：

```bash
git clone https://github.com/vvvvyyy/pptx-compare-skill.git .agents/skills/compare
```

**全局安装**（所有项目通用）：

```bash
git clone https://github.com/vvvvyyy/pptx-compare-skill.git ~/.gemini/config/skills/compare
```

安装完成后在终端运行一次 `/skills reload`，之后在对话中直接输入 `/compare`（可裸敲自动推断当前目录/会话版本链，也可附带文件路径）即可触发。

### 2. Claude Code / Codex / 其他支持 SKILL.md 的工具

```bash
git clone https://github.com/vvvvyyy/pptx-compare-skill.git .claude/skills/compare
```

---

## 独立命令行用法

### 5 秒体验（自带虚构演示 PPTX 生成器）

```bash
# 1. 生成 3 份虚构演示 PPTX（覆盖：文字改动、仅改字色、纯新增页、已删除页、无改动页）
python scripts/make_demo_decks.py --outdir demo

# 2. 生成三版本双基线离线对比 HTML
python scripts/compare_pptx.py \
  --base demo/roadmap_v1.pptx \
  --prev demo/roadmap_v2.pptx \
  --new  demo/roadmap_v3.pptx \
  --base-label "初版 V1" \
  --prev-label "上一轮 V2" \
  --new-label  "新版 V3"
```

双击打开 `demo/roadmap_v3_版本对比.html` 即可体验顶部「对比上一轮 / 对比初版」切换与红框联动！

### 常用参数说明

| 参数 | 必填 | 说明 |
|---|:---:|---|
| `--base <path>` | 是 | 初版 PPTX 路径 |
| `--prev <path>` | 否 | 上一轮 PPTX 路径（省略或与 `--base` 相同则自动降级为双版本模式） |
| `--new <path>` | 是 | 最新版 PPTX 路径 |
| `--output <path>` | 否 | 输出 HTML 路径；默认落在 `--new` 同目录并命名为 `<最新版名>_版本对比.html`（若已存在自动顺延 `_2`，不覆写旧成品） |
| `--overwrite` | 否 | 允许覆盖已存在的目标 HTML |
| `--base-label` / `--prev-label` / `--new-label` | 否 | 自定义顶部与左右图栏的版本简称 |
| `--title <str>` | 否 | 自定义 HTML 页面标题 |
| `--plan <page_plan.json>` | 否 | 可选：对接 `ppt-master --roundtrip` 的 `page_plan.json` 精确映射初版 |
| `--extra-sources-json <path>` | 否 | 可选：多份源 PPT 拼成一册时，补充挂载其他初版来源映射 |
| `--pixel-threshold <float>` | 否 | 「仅样式/图片变化」像素变化占比阈值（默认 `0.0025`，即 0.25%） |
| `--dpi <int>` | 否 | 幻灯片渲染分辨率（默认 `115`） |
| `--max-width <int>` | 否 | 内嵌 JPEG 最大宽度像素（默认 `1120`） |
| `--jpeg-quality <int>` | 否 | JPEG 压缩质量（默认 `82`） |
| `--render-script <path>` | 否 | 自定义外部 PPTX→PNG 渲染脚本（需支持 `<pptx> --outdir <dir> --dpi <dpi>`） |
| `--cache-dir <dir>` | 否 | 自定义 PNG 缓存目录（默认使用系统临时目录） |
| `--json-summary <path>` | 否 | 输出结构化对比统计 JSON，便于脚本或 AI Agent 自动校验 |

---

## 目录结构

```text
pptx-compare-skill/
├── SKILL.md                  # AI Agent Skill 规范入口（name: compare）
├── README.md                 # 中文说明文档
├── README_EN.md              # English Documentation
├── LICENSE                   # MIT License
├── requirements.txt          # Python 依赖
├── docs/                     # 脱敏 HTML 界面效果展示图
│   ├── preview_diff_boxes.png
│   ├── preview_base_switch.png
│   └── preview_style_and_deleted.png
└── scripts/
    ├── compare_pptx.py       # 核心单入口对比与离线 HTML 生成引擎
    └── make_demo_decks.py    # 虚构演示 PPTX 生成器（快速试用与回归测试）
```

---

## 路线图

- [x] PPTX 双基线（上一轮 / 初版）一键切换与单文件离线 HTML
- [x] 表格单元格 / DrawingML 组合图形 / 多行段落 / OLE 对象 1 对 1 红框定位
- [x] 无映射自动跨页 DP 对齐与已删除页卡片
- [x] 像素级「仅样式/图片变化」感知与图片哈希去重池
- [ ] 后续扩展：Word (`.docx`) 与 Excel (`.xlsx`) 适配器

---

## License

[MIT License](./LICENSE) © 2026 [vvvvyyy](https://github.com/vvvvyyy)
