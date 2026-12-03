# ppt-skill

`ppt-skill` 是一个用于生成、修改和视觉检查 PowerPoint（`.pptx`）演示文稿的 Agent Skill。它以 **JSON 内容计划 + Python 封装组件 + PDF/PNG 渲染复检** 为核心，适合经营汇报、季度复盘、路演、培训课件和模板数据页更新。

项目既可以作为 Agent Skill 加载，也可以直接通过命令行使用。

## 1. 项目解决什么问题

- **减少重复排版：** 将封面、目录、KPI、图表、表格等常用页面封装为可复用组件，避免每次手工调整位置、字号和配色。
- **保证内容可编辑：** 使用 PowerPoint 原生文本、形状、图表和表格，不把普通文字或表格贴成模糊图片。
- **统一整份演示文稿的视觉：** 通过主题 JSON 统一管理颜色、字体、字号和页面网格，默认正文及辅助文字不小于 14pt。
- **安全更新现有模板：** 保留原文件、页面尺寸、母版和版式关系，支持在原页重建内容或指定位置插页。
- **弥补生成库无法预览的问题：** 在生成后执行静态预检，并将 PPTX 转为 PDF 和逐页 PNG，供 Agent 或用户检查文字截断、重叠、错位和对比度问题。

命令行输入是 UTF-8 JSON。根据主题、大纲或参考资料策划 JSON 的工作由 Agent 按 `SKILL.md` 完成；生成脚本本身不解析 Word、PDF 或 Markdown 资料。

## 2. 主要功能

### 从零生成

- 默认生成 16:9 宽屏演示文稿，尺寸为 13.333 × 7.5 英寸。
- 提供 8 类页面组件：`cover`、`agenda`、`two_column`、`kpi`、`chart`、`table`、`timeline`、`closing`。
- 支持原生 `column`、`bar`、`line`、`pie`、`doughnut` 图表。
- 支持自定义主题、文档属性、观点式标题、要点、结论条和图表解读栏。

### 模板修改

- 使用现有 `.pptx` 作为模板，不重新创建空白 Presentation。
- `replace_slide`：清除目标页自有形状，在原位置重建页面，保留该页母版和版式。
- `insert_at`：将新页插入指定位置，后续页面顺移；省略定位字段时追加到末尾。
- `replace_slide` 与 `insert_at` 互斥，页码均从 1 开始。
- 默认读取模板主题 XML 中的颜色和字体，也可用 `--theme` 显式指定主题。
- 保留模板页面尺寸，并刷新本 Skill 创建的页码；不会强行改写模板中普通文本形式的页码。
- 输出路径必须与输入模板不同，防止意外覆盖。

> 模板更新是“目标页重建”，不是对任意现有文本框或图表工作簿进行局部赋值。只有 `replace_slide` 指定的页面会被清空；插页会改变页序，本 Skill 创建的页码会相应刷新。

### 静态预检与渲染复检

- 检查元素越界、显式小字号、疑似文字溢出和文本框重叠。
- 支持用 `--slides` 只预检本次修改的页面，用 `--strict` 将警告也视为失败。
- 自动执行 PPTX → PDF → 每页 PNG，并生成 `contact-sheet.png` 总览图。
- 默认渲染分辨率为 144 DPI；16:9 页面输出为 1920 × 1080。
- 静态溢出检查是估算，不能替代最终图片检查。Agent 工作流要求查看每一页 PNG，修复后重新生成和渲染。

### 项目结构

```text
skills/ppt-skill/
├── SKILL.md                         # Agent 触发描述与工作流
├── requirements.txt                 # Python 依赖
├── examples/
│   ├── business_review.json         # 8 页完整商业汇报示例
│   └── template_update.json         # 替换第 3 页并插入第 8 页
├── references/
│   ├── content-schema.md            # JSON 字段与约束
│   ├── design.md                    # 版式和视觉规范
│   └── themes/default.json          # 默认主题
└── scripts/
    ├── build_deck.py                # 生成与模板修改 CLI
    ├── ppt_components.py            # 页面和原生组件
    ├── theme.py                     # 主题加载与模板主题提取
    ├── check_deck.py                # 静态预检
    ├── render_slides.py             # PDF/PNG 渲染
    └── export_powerpoint.ps1        # Windows PowerPoint PDF 导出
```

## 3. 安装方法

### 3.1 环境要求

- Python 3.10 或更高版本。
- 生成和静态预检只需要 Python 依赖。
- PDF/PNG 渲染还需要以下任一后端：
  - **LibreOffice：** 默认首选，支持 Windows、macOS 和 Linux，需让 `soffice` 位于 PATH，或通过 `--soffice` 指定路径。
  - **Windows 本机 Microsoft PowerPoint：** 未找到 LibreOffice 时自动使用，通过 Windows PowerShell 和 COM 导出，不需要 `pywin32`。

### 3.2 创建虚拟环境并安装依赖

在项目根目录执行：

```bash
python -m venv .venv
```

激活虚拟环境：

```bash
# Windows PowerShell
.venv\Scripts\Activate.ps1

# Windows Git Bash
source .venv/Scripts/activate

# macOS / Linux
source .venv/bin/activate
```

安装依赖：

```bash
python -m pip install -r skills/ppt-skill/requirements.txt
```

验证安装：

```bash
python -c "import pptx, fitz, PIL, matplotlib"
python skills/ppt-skill/scripts/build_deck.py --help
python skills/ppt-skill/scripts/render_slides.py --help
```

### 3.3 作为 Agent Skill 加载

将 `skills/ppt-skill/` **整个目录**放入所用 Agent 的 Skills 搜索目录，并确保 `SKILL.md` 位于该目录根部。具体搜索目录和启用方式以宿主 Agent 的配置为准。

只使用命令行时不需要注册 Skill。

## 4. 使用方法

以下命令均从项目根目录执行。

### 4.1 从零生成完整示例

```bash
python skills/ppt-skill/scripts/build_deck.py --plan skills/ppt-skill/examples/business_review.json --output artifacts/business_review.pptx
python skills/ppt-skill/scripts/check_deck.py artifacts/business_review.pptx --strict
python skills/ppt-skill/scripts/render_slides.py artifacts/business_review.pptx --output-dir artifacts/business_review_rendered
```

第一条命令生成 8 页 PPTX；第二条执行静态预检；第三条生成 PDF、8 张逐页 PNG 和总览图。输出目录不存在时会自动创建。

### 4.2 基于现有模板更新页面

先完成上一节的示例生成，再执行：

```bash
python skills/ppt-skill/scripts/build_deck.py --plan skills/ppt-skill/examples/template_update.json --template artifacts/business_review.pptx --output artifacts/business_review_updated.pptx
python skills/ppt-skill/scripts/check_deck.py artifacts/business_review_updated.pptx --slides 3,8 --strict
python skills/ppt-skill/scripts/render_slides.py artifacts/business_review_updated.pptx --output-dir artifacts/business_review_updated_rendered
```

该示例会：

1. 用新的原生图表重建原第 3 页。
2. 在第 8 页插入一组 KPI。
3. 将原结束页顺移到第 9 页。
4. 保留原 `business_review.pptx`，另存更新版。

### 4.3 自定义内容计划和主题

完整的页面字段、数量限制和 JSON 示例见 [JSON 内容计划参考](skills/ppt-skill/references/content-schema.md)。版式规范见 [design.md](skills/ppt-skill/references/design.md)，默认颜色和字体见 [default.json](skills/ppt-skill/references/themes/default.json)。

常用参数：

| 命令 | 参数 | 作用 |
|---|---|---|
| `build_deck.py` | `--plan` | 必填，UTF-8 JSON 内容计划 |
| `build_deck.py` | `--output` | 必填，输出 `.pptx` 路径 |
| `build_deck.py` | `--template` | 可选，现有模板；启用替换、插入或追加 |
| `build_deck.py` | `--theme` | 可选，自定义主题 JSON，覆盖默认/模板主题 |
| `build_deck.py` | `--layout` | 可选，新增页面使用的精确版式名称 |
| `check_deck.py` | `--slides 1,3,5-8` | 只检查指定页码或范围 |
| `check_deck.py` | `--strict` | 存在警告时也返回非零退出码 |
| `render_slides.py` | `--output-dir` | 指定 PDF、PNG 和总览图目录 |
| `render_slides.py` | `--dpi 144` | 设置渲染分辨率，支持 72–300 |
| `render_slides.py` | `--backend auto` | 自动选择 LibreOffice 或 Windows PowerPoint |
| `render_slides.py` | `--soffice` | 显式指定 LibreOffice 可执行文件路径 |

渲染完成后，先查看 `contact-sheet.png`，再逐页查看 `slide-*.png`。若发现排版问题，应修改 JSON、主题或组件源码后重新生成，而不是把静态预检通过视为视觉检查完成。

## 5. 输入输出示例

### 5.1 最小有效 JSON 输入

将以下内容保存为 `plan.json`：

```json
{
  "title": "区域收入保持增长",
  "deck_label": "2026 Q3 经营复盘 · 示例数据",
  "slides": [
    {
      "type": "cover",
      "subtitle": "区域经营分析",
      "author": "经营分析组",
      "date": "2026-10"
    },
    {
      "type": "chart",
      "title": "华东收入高于其他区域",
      "chart_type": "bar",
      "categories": ["华东", "华南", "华北"],
      "series": [
        {"name": "2026Q3", "values": [420, 310, 265]}
      ],
      "unit": "万元",
      "show_values": true
    },
    {
      "type": "closing",
      "title": "优先复制华东增长打法",
      "subtitle": "谢谢 · 欢迎讨论"
    }
  ]
}
```

封面未提供页面级 `title`，因此使用顶层标题。图表的 `values` 必须是数字，且数量与 `categories` 一致。

### 5.2 生成命令与输出文件

```bash
python skills/ppt-skill/scripts/build_deck.py --plan plan.json --output artifacts/region_review.pptx
python skills/ppt-skill/scripts/check_deck.py artifacts/region_review.pptx --strict
python skills/ppt-skill/scripts/render_slides.py artifacts/region_review.pptx --output-dir artifacts/region_review_rendered
```

输出结构：

```text
artifacts/
├── region_review.pptx                 # 3 页、16:9、原生可编辑对象
└── region_review_rendered/
    ├── region_review.pdf              # 3 页 PDF
    ├── slide-001.png                  # 封面
    ├── slide-002.png                  # 原生条形图
    ├── slide-003.png                  # 结束页
    └── contact-sheet.png              # 3 页总览
```

### 5.3 项目内置示例

| 输入 | 输出 |
|---|---|
| `examples/business_review.json` | 8 页商业汇报，覆盖全部 8 类页面组件 |
| `examples/template_update.json` + 上述 8 页 PPTX | 9 页更新版：替换第 3 页、插入第 8 页，结束页移至第 9 页 |
| 任意有效 PPTX + `render_slides.py` | 同名 PDF、每页 `slide-001.png` 等图片及 `contact-sheet.png` |

更多 Agent 侧工作流和验收要求见 [skills/ppt-skill/SKILL.md](skills/ppt-skill/SKILL.md)。
