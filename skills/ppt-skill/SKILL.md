---
name: ppt-skill
description: 高质量生成、编辑和视觉检查 PowerPoint（.pptx）演示文稿。当用户要求做 PPT、幻灯片、演示文稿、汇报或路演 deck、presentation、slides，根据主题、大纲或资料生成 PPT，以及修改现有 .pptx、更新数据页、替换或新增页面并保留模板母版风格时触发。默认使用 Python python-pptx 生成 16:9 原生可编辑图表、表格和常用版式，并完成 PDF/PNG 逐页渲染自检与修复。
---

# PPT Skill

## 采用唯一默认方案

- 使用 `python-pptx` 和本目录 `scripts/` 中的组件，不临时切换工具链。
- 从零生成时采用 16:9 宽屏（13.333 × 7.5 英寸）；修改模板时保留模板页面尺寸。
- 使用 `references/themes/default.json` 统一视觉；模板任务未显式指定主题时，自动继承模板主题色和字体。
- 优先使用 PowerPoint 原生文本、形状、图表和表格，保证内容可编辑、投影清晰。
- 仅在原生图表无法表达特殊可视化时使用 matplotlib；导出至少 200 DPI 的透明 PNG，不把普通文字或表格截图贴入页面。
- 将内容写成 JSON 计划，再调用脚本生成；不要在对话里堆叠一次性绘图代码。

## 工作流

### 1. 结构化策划

**为什么：** 受众、目标和页面结论不清时，美化只会放大信息噪声；观点式标题能让受众即使只浏览标题也理解完整论证。

1. 明确受众、使用场景、期望行动、时长和页数。信息不足但可合理假设时直接继续，并列出假设；涉及真实业务数据时不得编造。
2. 先把资料拆成“背景 → 证据 → 判断 → 行动”，再映射为页面。执行“一页一个核心结论”，一页只回答一个关键问题。
3. 把每页标题写成完整判断，例如用“高价值客户贡献了主要收入增量”，不用“收入分析”。标题必须能被页面证据支持。
4. 每栏控制在 3–5 条短要点，每条尽量不超过两行；表格超过 7 行数据、时间轴超过 6 个节点时拆页。
5. 先写完整 JSON 计划再生成。按需读取 `references/content-schema.md`，不要凭空猜测字段。

### 2. 视觉系统统一

**为什么：** 稳定的色彩、字号和网格会降低理解成本；适度版式变化能维持注意力，但随机变化会破坏叙事连续性。

1. 按需读取 `references/design.md` 和默认主题。用主色建立品牌感、辅色呈现系列、强调色只突出关键结论；不为装饰增加第四种高饱和颜色。
2. 保持标题 26–34pt、正文 16–18pt、辅助文字不小于 14pt。禁止通过缩到 14pt 以下来硬塞内容，应删减或拆页。
3. 使用统一页边距、卡片间距和基线；优先留白，不把页面铺满。确保文字与背景对比清晰，不能只靠红绿区分状态。
4. 规划相邻页面时交替使用目录、双栏、KPI、图表、表格和时间轴，避免连续同构页面；连续数据比较可保留网格，但改变图表类型或重点标注。
5. 模板任务先观察原母版、版式、字体和颜色。只修改目标页，不重置整套模板，不覆盖原文件。

### 3. 代码化生成

**为什么：** 封装组件能稳定控制网格和样式，原生对象则避免模糊图片，并让后续改数据、改文字和复用模板成为可能。

在 Skill 根目录执行：

```bash
python scripts/build_deck.py --plan examples/business_review.json --output artifacts/business_review.pptx
```

- 使用 `cover`、`agenda`、`two_column`、`kpi`、`chart`、`table`、`timeline`、`closing` 组成完整叙事。
- 用原生 `chart` 呈现比较、趋势和构成；用原生 `table` 呈现精确值。保持数字格式、单位和来源一致。
- 生成图表时核对分类数量与系列值数量；数据标签过密时隐藏标签，保留坐标轴和结论标注。
- 仅在缺少依赖时执行 `python -m pip install -r requirements.txt`。

修改现有模板：

```bash
python scripts/build_deck.py \
  --plan examples/template_update.json \
  --template artifacts/business_review.pptx \
  --output artifacts/business_review_updated.pptx
```

- 在页面规格中设置 `"replace_slide": 3`，清空该页自有形状并在原页重建，保留其母版和版式；页码从 1 开始。
- 设置 `"insert_at": 8`，在指定位置插入新页；两者都不设置时追加到末尾。两者互斥。
- 默认从模板主题提取颜色和字体；仅在有明确品牌主题时添加 `--theme path/to/theme.json`。
- 用 `--layout "版式名称"` 指定新页版式；未指定时选择占位符最少的版式。输出路径必须与模板路径不同。

### 4. 渲染自检与修复

**为什么：** `python-pptx` 不执行最终排版，字体替换、图表标签和 PowerPoint 渲染都可能造成截断或重叠；只有查看最终页面才能发现这些问题。

每次生成或修改后都执行：

```bash
python scripts/check_deck.py artifacts/business_review.pptx --strict
python scripts/render_slides.py artifacts/business_review.pptx --output-dir artifacts/business_review_rendered
```

1. 先运行静态预检，处理越界、疑似文字溢出、文字框重叠和小于 14pt 的显式字号。模板任务用 `--slides 3,8` 限定本次变更页，同时渲染检查全部页面。
2. 渲染器默认寻找 LibreOffice；Windows 未安装 LibreOffice 时自动使用本机 PowerPoint 导出 PDF，再由 PyMuPDF 输出每页 144 DPI PNG 和总览图。也可用 `--backend libreoffice` 或 `--backend powerpoint` 明确指定。
3. 先查看 `contact-sheet.png` 检查节奏和一致性，再逐页查看 `slide-*.png`。不能只看总览图就宣称完成逐页检查。
4. 重点检查文字截断、元素重叠、边距不齐、留白失衡、对比度不足、图表标签碰撞、表格密度和模板风格突变。
5. 发现问题时修改 JSON、主题或组件源码，重新生成并再次预检、渲染、查看。重复直到问题关闭；不得只报告问题而不修复。
6. 若两种 PDF 导出后端都不可用，明确说明自检被阻塞，给出安装 LibreOffice 或配置本机 PowerPoint 的要求；不得把未渲染的交付描述为“已通过视觉检查”。

## 脚本职责

- `scripts/build_deck.py`：校验 JSON 计划，支持从零生成、模板替换和指定位置插页。
- `scripts/ppt_components.py`：封装八类常用版式及原生图表、表格。
- `scripts/theme.py`：加载主题并从模板提取主题色和字体。
- `scripts/check_deck.py`：在渲染前发现明确的结构和字号问题。
- `scripts/render_slides.py`：执行 PPTX → PDF → 每页 PNG，并生成页面总览图。
- `scripts/export_powerpoint.ps1`：在 Windows 上通过本机 PowerPoint 完成 PDF 导出兜底。

## 交付前检查

- 确保标题串联后能独立表达论证，所有数据有依据，页面没有大段纯文字。
- 确保正文与辅助文字不小于 14pt，相邻页面有节奏变化，图表与表格仍可编辑。
- 确保模板任务保留原文件、母版和页面尺寸，插入后的页码正确。
- 确保静态预检通过、PDF 页数与 PPTX 一致，并已查看每一页 PNG。
- 交付 `.pptx`，按用户需要提供 PDF；保留 JSON 计划以便复用，不交付检查产生的临时缓存。

## 典型测试用例

### 1. 从零生成商业汇报 PPT

运行：

```bash
python scripts/build_deck.py --plan examples/business_review.json --output artifacts/business_review.pptx
python scripts/check_deck.py artifacts/business_review.pptx --strict
python scripts/render_slides.py artifacts/business_review.pptx --output-dir artifacts/business_review_rendered
```

预期：生成 8 页 16:9 商业汇报，覆盖八种组件；图表和表格可编辑；逐页 PNG 无截断、重叠、错位和低对比度，标题能组成完整管理结论。

### 2. 基于现有模板更新数据页

先用用例 1 的产物作为模板，再运行：

```bash
python scripts/build_deck.py --plan examples/template_update.json --template artifacts/business_review.pptx --output artifacts/business_review_updated.pptx
python scripts/check_deck.py artifacts/business_review_updated.pptx --slides 3,8 --strict
python scripts/render_slides.py artifacts/business_review_updated.pptx --output-dir artifacts/business_review_updated_rendered
```

预期：第 3 页在原位置替换为更新后的原生图表，第 8 页插入新 KPI，原结束页顺移至第 9 页；原模板不变，页面尺寸、母版和主题保持一致，全部页面完成渲染复检。
