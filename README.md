# PPTX Design

PPT 演示文稿设计工具集。支持从内容策划到 HTML 预览、再到可编辑 PPTX 文件的完整工作流，适合快速生成结构化、视觉统一的专业演示文稿。

## 核心特性

- **多种输出模式**：支持 HTML 预览、原生可编辑 PPTX、HTML-to-PPTX 高保真转换三种模式
- **品牌设计系统**：内置完整的设计规范（色板、字体、间距、版式），确保演示文稿视觉一致
- **HTML-to-PPTX 转换**：默认保留对象类型，普通形状/线条/表格/图片/文字/icon/显式数据图表转为原生 PPT 对象，只有显式标记的复杂视觉模块才截图
- **自动化工具链**：项目初始化、编译打包、导出转换一键完成

## 输出模式

| 用户意图 | 推荐模式 |
|---|---|
| 需要 PPTX / PowerPoint / 可编辑文件 | 原生可编辑 PPTX |
| 快速预览 / 网页展示 | HTML 预览 |
| 复杂 CSS 视觉设计需转为 PPTX | HTML-to-PPTX |
| 仅需内容策划 | 先出内容大纲，再选输出格式 |

## 安装

```bash
# 安装 Node 依赖
npm --prefix scripts install

# 如需 HTML-to-PPTX 功能，安装 Playwright Chromium
npx --prefix scripts playwright install chromium
```

## 快速开始

### 1. 初始化项目

```bash
node scripts/init_project.js my-presentation
```

### 2. 编写内容

编辑 `my-presentation/deck.json`，定义幻灯片的内容、类型和布局。

### 3. 生成幻灯片

在 `my-presentation/slides/` 下为每页创建 `slide_NN.js` 文件，定义布局和样式。

### 4. 编译输出

```bash
# 编译为 PPTX
node scripts/compile.js --dir my-presentation/slides --out my-presentation/output/my-presentation.pptx

# HTML-to-PPTX 转换
npm --prefix scripts run html-to-pptx -- \
  --html my-presentation/html/deck.html \
  --out my-presentation/output/my-presentation.pptx \
  --width 1280 --height 720

# 多文件 HTML deck 逐页转换
npm --prefix scripts run html-to-pptx -- \
  --slides-dir my-presentation/html/slides \
  --out my-presentation/output/my-presentation.pptx \
  --width 1280 --height 720

# 复制兼容与交付审计
npm --prefix scripts run audit-pptx -- my-presentation/output/my-presentation.pptx --strict
```

## 项目结构

```text
my-presentation/
├── deck.json                 # 内容数据源（事实来源）
├── slides/
│   ├── theme.js              # 主题配置（色板、字体、间距）
│   ├── slide_01.js           # 第 1 页
│   ├── slide_02.js           # 第 2 页
│   └── ...
├── html/
│   └── deck.html             # HTML 预览文件
└── output/
    ├── my-presentation.pptx  # 最终 PPTX 文件
    └── my-presentation.html  # 最终 HTML 文件
```

## 技术细节

### 画布规格

- JS 源文件兼容旧 `10 × 5.625` 英寸坐标，编译器自动放大并输出标准宽屏 `13.333 × 7.5` 英寸 PPTX
- 安全边距：左右 `0.5`、顶部 `0.5`、底部 `0.4` 英寸
- HTML 转 PPTX 画布推荐 `1280 × 720`（20px ≈ 15pt）

### 字体规范

| 元素 | 字号 |
|---|---:|
| 封面标题 | 44-60 pt |
| 页面标题 | 28-36 pt |
| 章节标题 | 18-24 pt |
| 正文 | 14-16 pt |
| 注释/来源 | 10-12 pt |
| 大数字 | 60-96 pt |

### HTML-to-PPTX 转换要点

- 普通 CSS 卡片、面板、圆角矩形、圆形、分割线、基础阴影、边框和填充默认转为原生 PPT 形状
- HTML `<table>` 默认转为原生 PPT 表格，`<img>` 默认转为 PPT 图片对象，`data-ppt-chart` 显式 JSON 图表默认转为原生 PPT 图表，DOM 文本默认转为可编辑文本框
- 简单线性 inline SVG icon 默认转为原生 PPT icon 形状；复杂 SVG/filter/mask/canvas 才作为截图例外
- `data-ppt-component`、`data-ppt-module`、`data-ppt-snapshot` 只用于明确接受不可编辑的复杂视觉模块，不要加在普通卡片或图形上
- 转换会写出 sibling manifest，可用 `audit-pptx --strict` 检查 text lift、截图覆盖率、icon fallback、native chart 和大图风险

## 内容设计原则

- **金字塔结构**：先结论，再分组支撑
- **每页一信息**：标题写结论性主张，不写泛泛标签
- **要点精简**：每页不超过 5 条要点，每条简短
- **视觉证据**：优先使用图表、表格、图标等可视化方式
- **字体克制**：全稿最多 2 种字体，3 种以内辅助色

## 参考文档

| 文档 | 说明 |
|---|---|
| `references/design-system-pptx.md` | 色板、字体、间距和样式配方 |
| `references/basic-layout-variants.md` | 基础版式变体 |
| `references/slide-types-pptx.md` | PptxGenJS 常见页面类型模板 |
| `references/pptxgenjs-guide.md` | PptxGenJS API 详解与踩坑 |
| `references/components.md` | deck.json 组件 Schema |
| `references/layouts.md` | 扩展 Web 风格版式目录 |
| `references/html-to-pptx.md` | HTML-to-PPTX 转换详细指南 |
| `references/qa-checklist.md` | 最终校验清单 |
| `references/quality-gates-huashu.md` | Huashu 风格的复制兼容、品牌组件、反 slop 与交付评审门禁 |

## 许可证

MIT
