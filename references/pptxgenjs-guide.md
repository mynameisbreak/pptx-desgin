# PptxGenJS API 完整指南

这份文件是 PPTX 模式生成所需的 PptxGenJS API 参考。
覆盖所有常用 API，包含代码示例和常见陷阱。

用途：
- 当编写 PptxGenJS 页面代码时按需查阅
- 确保所有代码符合 API 规范，避免文件损坏

---

## 安装与基础结构

```bash
npm install pptxgenjs
```

```javascript
const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";  // 10" × 5.625"
pres.author = "演示者";
pres.title = "演示文稿标题";

// ... 添加页面 ...

pres.writeFile({ fileName: "output.pptx" });
```

### 画布尺寸

| 布局 | 尺寸（英寸） |
|------|-------------|
| `LAYOUT_16x9` | 10" × 5.625" |
| `LAYOUT_16x10` | 10" × 6.25" |
| `LAYOUT_4x3` | 10" × 7.5" |
| `LAYOUT_WIDE` | 13.3" × 7.5" |

**本项目统一使用 `LAYOUT_16x9`。**

---

## 文本与格式

### 基础文本

```javascript
slide.addText("简单文本", {
  x: 1, y: 1, w: 8, h: 2,
  fontSize: 24, fontFace: "Microsoft YaHei",
  color: "0f172a", bold: true,
  align: "center", valign: "middle",
});
```

### 富文本数组

```javascript
slide.addText([
  { text: "加粗 ", options: { bold: true } },
  { text: "斜体 ", options: { italic: true } },
], { x: 1, y: 3, w: 8, h: 1 });
```

### 多行文本

```javascript
slide.addText([
  { text: "第一行", options: { breakLine: true } },
  { text: "第二行", options: { breakLine: true } },
  { text: "第三行" },  // 最后一项不需要 breakLine
], { x: 0.5, y: 0.5, w: 8, h: 2 });
```

### 文本框内边距

```javascript
// 需要与其他元素（形状、图标）精确对齐时设为 0
slide.addText("标题", {
  x: 0.5, y: 0.3, w: 9, h: 0.6,
  margin: 0,
});
```

### 字符间距

```javascript
// 使用 charSpacing，不是 letterSpacing（后者被静默忽略）
slide.addText("间距文字", { x: 1, y: 1, w: 8, h: 1, charSpacing: 6 });
```

---

## 列表与项目符号

### 多项目列表

```javascript
// ✅ 正确：使用 bullet: true
slide.addText([
  { text: "第一项", options: { bullet: true, breakLine: true } },
  { text: "第二项", options: { bullet: true, breakLine: true } },
  { text: "第三项", options: { bullet: true } },  // 最后一项不需要 breakLine
], { x: 0.5, y: 0.5, w: 8, h: 3 });

// ❌ 错误：禁止使用 unicode 符号
slide.addText("• 第一项", { ... });  // 会产生双重符号
```

### 子项与编号

```javascript
{ text: "子项", options: { bullet: true, indentLevel: 1 } }
{ text: "第一", options: { bullet: { type: "number" }, breakLine: true } }
```

---

## 形状

### 基本形状

```javascript
// 矩形
slide.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 0.8, w: 1.5, h: 3.0,
  fill: { color: "FF0000" }, line: { color: "000000", width: 2 },
});

// 圆形
slide.addShape(pres.shapes.OVAL, {
  x: 4, y: 1, w: 2, h: 2, fill: { color: "0000FF" },
});

// 线条
slide.addShape(pres.shapes.LINE, {
  x: 1, y: 3, w: 5, h: 0,
  line: { color: "FF0000", width: 3, dashType: "dash", endArrowType: "triangle" },
});
```

### 圆角矩形

```javascript
// rectRadius 仅对 ROUNDED_RECTANGLE 有效
slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
  x: 1, y: 1, w: 3, h: 2,
  fill: { color: "FFFFFF" }, rectRadius: 0.1,
});
```

### 透明度

```javascript
slide.addShape(pres.shapes.RECTANGLE, {
  x: 1, y: 1, w: 3, h: 2,
  fill: { color: "0088CC", transparency: 50 },
});
```

### 阴影

```javascript
slide.addShape(pres.shapes.RECTANGLE, {
  x: 1, y: 1, w: 3, h: 2,
  fill: { color: "FFFFFF" },
  shadow: { type: "outer", color: "000000", blur: 6, offset: 2, angle: 135, opacity: 0.15 },
});
```

阴影参数：

| 属性 | 类型 | 范围 | 说明 |
|------|------|------|------|
| `type` | string | `"outer"`, `"inner"` | 外阴影或内阴影 |
| `color` | string | 6位十六进制 | 无 `#` 前缀 |
| `blur` | number | 0–100 pt | 模糊半径 |
| `offset` | number | 0–200 pt | **必须 ≥ 0**，负值损坏文件 |
| `angle` | number | 0–359 度 | 135=右下, 270=上方 |
| `opacity` | number | 0.0–1.0 | 用此控制透明度 |

---

## 图片

### 图片来源

```javascript
// 文件路径
slide.addImage({ path: "images/chart.png", x: 1, y: 1, w: 5, h: 3 });

// URL
slide.addImage({ path: "https://example.com/image.jpg", x: 1, y: 1, w: 5, h: 3 });

// Base64（最快，无文件IO）
slide.addImage({ data: "image/png;base64,iVBORw0KGgo...", x: 1, y: 1, w: 5, h: 3 });
```

### 图片选项

```javascript
slide.addImage({
  path: "image.png",
  x: 1, y: 1, w: 5, h: 3,
  rotate: 45,           // 旋转角度
  rounding: true,       // 圆形裁剪
  transparency: 50,     // 透明度 0-100
  flipH: true,          // 水平翻转
  altText: "描述",       // 无障碍文本
});
```

### 图片缩放模式

```javascript
{ sizing: { type: 'contain', w: 4, h: 3 } }  // 适应，保持比例
{ sizing: { type: 'cover', w: 4, h: 3 } }     // 填满，保持比例
{ sizing: { type: 'crop', x: 0.5, y: 0.5, w: 2, h: 2 } }  // 裁剪
```

### 保持比例计算

```javascript
const origW = 1978, origH = 923, maxH = 3.0;
const calcW = maxH * (origW / origH);
const centerX = (10 - calcW) / 2;
slide.addImage({ path: "image.png", x: centerX, y: 1.2, w: calcW, h: maxH });
```

### 支持格式

- PNG、JPG、GIF（GIF动画在 Microsoft 365 中可用）
- SVG（在现代 PowerPoint/Microsoft 365 中可用）

---

## 图标

使用 react-icons 生成 SVG 图标，然后用 sharp 光栅化为 PNG。

### 安装

```bash
npm install react-icons react react-dom sharp
```

### 渲染图标

```javascript
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const { FaCheckCircle } = require("react-icons/fa");

function renderIconSvg(IconComponent, color = "#000000", size = 256) {
  return ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComponent, { color, size: String(size) })
  );
}

async function iconToBase64Png(IconComponent, color, size = 256) {
  const svg = renderIconSvg(IconComponent, color, size);
  const pngBuffer = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + pngBuffer.toString("base64");
}
```

### 添加图标到页面

```javascript
const iconData = await iconToBase64Png(FaCheckCircle, "#4472C4", 256);
slide.addImage({
  data: iconData,
  x: 1, y: 1, w: 0.5, h: 0.5,
});
```

### 图标库

| 库 | 安装包 | 说明 |
|----|--------|------|
| Font Awesome | `react-icons/fa` | 最全面 |
| Material Design | `react-icons/md` | Google 风格 |
| Heroicons | `react-icons/hi` | 简洁现代 |
| Bootstrap Icons | `react-icons/bi` | Bootstrap 风格 |

---

## 背景

```javascript
// 纯色
slide.background = { color: "F1F1F1" };

// 带透明度
slide.background = { color: "FF3399", transparency: 50 };

// 图片URL
slide.background = { path: "https://example.com/bg.jpg" };

// Base64图片
slide.background = { data: "image/png;base64,iVBORw0KGgo..." };
```

---

## 表格

### 基础表格

```javascript
slide.addTable([
  ["表头1", "表头2"],
  ["单元格1", "单元格2"],
], {
  x: 1, y: 1, w: 8, h: 2,
  border: { pt: 1, color: "999999" },
  fill: { color: "F1F1F1" },
});
```

### 高级表格（带样式）

```javascript
const tableData = [
  [
    { text: "表头", options: { fill: { color: "6699CC" }, color: "FFFFFF", bold: true } },
    { text: "表头", options: { fill: { color: "6699CC" }, color: "FFFFFF", bold: true } },
  ],
  [
    { text: "合并单元格", options: { colspan: 2 } },
  ],
];
slide.addTable(tableData, {
  x: 1, y: 3.5, w: 8,
  colW: [4, 4],
});
```

---

## 图表

### 柱状图

```javascript
slide.addChart(pres.charts.BAR, [{
  name: "销售额", labels: ["Q1", "Q2", "Q3", "Q4"], values: [4500, 5500, 6200, 7100],
}], {
  x: 0.5, y: 0.6, w: 6, h: 3, barDir: "col",
  showTitle: true, title: "季度销售额",
});
```

### 折线图

```javascript
slide.addChart(pres.charts.LINE, [{
  name: "温度", labels: ["1月", "2月", "3月"], values: [32, 35, 42],
}], { x: 0.5, y: 4, w: 6, h: 3, lineSize: 3, lineSmooth: true });
```

### 饼图

```javascript
slide.addChart(pres.charts.PIE, [{
  name: "份额", labels: ["A", "B", "其他"], values: [35, 45, 20],
}], { x: 7, y: 1, w: 5, h: 4, showPercent: true });
```

### 美化图表

```javascript
slide.addChart(pres.charts.BAR, chartData, {
  x: 0.5, y: 1, w: 9, h: 4, barDir: "col",

  // 自定义颜色
  chartColors: ["0D9488", "14B8A6", "5EEAD4"],

  // 清洁背景
  chartArea: { fill: { color: "FFFFFF" }, roundedCorners: true },

  // 柔和坐标轴标签
  catAxisLabelColor: "64748B",
  valAxisLabelColor: "64748B",

  // 网格线
  valGridLine: { color: "E2E8F0", size: 0.5 },
  catGridLine: { style: "none" },

  // 数据标签
  showValue: true,
  dataLabelPosition: "outEnd",
  dataLabelColor: "1E293B",

  showLegend: false,
});
```

### 图表类型

BAR, LINE, PIE, DOUGHNUT, SCATTER, BUBBLE, RADAR

---

## 幻灯片母版

```javascript
pres.defineSlideMaster({
  title: "TITLE_SLIDE",
  background: { color: "283A5E" },
  objects: [{
    placeholder: { options: { name: "title", type: "title", x: 1, y: 2, w: 8, h: 2 } },
  }],
});

const titleSlide = pres.addSlide({ masterName: "TITLE_SLIDE" });
titleSlide.addText("标题", { placeholder: "title" });
```

---

## 常见陷阱（⚠️ 必须避免）

### 1. 禁止使用 `#` 前缀

```javascript
color: "FF0000"      // ✅ 正确
color: "#FF0000"     // ❌ 导致文件损坏
```

### 2. 禁止在颜色字符串中编码透明度

```javascript
shadow: { color: "00000020" }                        // ❌ 8位十六进制损坏文件
shadow: { color: "000000", opacity: 0.12 }           // ✅ 使用 opacity 属性
```

### 3. 使用 `bullet: true`，禁止 unicode 符号

### 4. 多行文本数组项之间使用 `breakLine: true`

### 5. 项目符号列表避免使用 `lineSpacing`，改用 `paraSpaceAfter`

### 6. 每次创建新的 presentation 实例，不要复用

### 7. 禁止复用选项对象

PptxGenJS 会原地修改对象（如将阴影值转换为 EMU）。多个调用共享同一对象会损坏第二个形状。

```javascript
// ❌ 错误：复用阴影对象
const shadow = { type: "outer", blur: 6, offset: 2, color: "000000", opacity: 0.15 };
slide.addShape(pres.shapes.RECTANGLE, { shadow, ... });
slide.addShape(pres.shapes.RECTANGLE, { shadow, ... });

// ✅ 正确：每次创建新对象
const makeShadow = () => ({ type: "outer", blur: 6, offset: 2, color: "000000", opacity: 0.15 });
slide.addShape(pres.shapes.RECTANGLE, { shadow: makeShadow(), ... });
slide.addShape(pres.shapes.RECTANGLE, { shadow: makeShadow(), ... });
```

### 8. ROUNDED_RECTANGLE 不要搭配矩形强调条

```javascript
// ❌ 错误：矩形强调条无法覆盖圆角
slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { ... });
slide.addShape(pres.shapes.RECTANGLE, { x: 1, y: 1, w: 0.08, h: 1.5, ... });

// ✅ 正确：统一使用 RECTANGLE
slide.addShape(pres.shapes.RECTANGLE, { ... });
slide.addShape(pres.shapes.RECTANGLE, { x: 1, y: 1, w: 0.08, h: 1.5, ... });
```

### 9. `offset` 必须 ≥ 0

```javascript
shadow: { offset: -2 }  // ❌ 负值损坏文件
shadow: { offset: 2 }   // ✅ 正确
```

---

## 快速参考

| 类别 | 可用值 |
|------|--------|
| 形状 | RECTANGLE, OVAL, LINE, ROUNDED_RECTANGLE |
| 图表 | BAR, LINE, PIE, DOUGHNUT, SCATTER, BUBBLE, RADAR |
| 布局 | LAYOUT_16x9 (10"×5.625"), LAYOUT_16x10, LAYOUT_4x3, LAYOUT_WIDE |
| 对齐 | "left", "center", "right" |
| 垂直对齐 | "top", "middle", "bottom" |
| 数据标签位置 | "outEnd", "inEnd", "center" |
| 线条类型 | "solid", "dash", "dashDot", "lgDash", "sysDot" |
| 线条箭头 | "none", "arrow", "triangle", "stealth", "diamond", "oval" |
