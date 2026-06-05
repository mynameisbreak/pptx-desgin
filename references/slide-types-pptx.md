# PPTX 页面类型与代码模式

这份文件将 ppt-design 的 11 种基础页面类型映射到 PptxGenJS 代码模式。
每种类型提供：布局选项、字号层级、元素定位、完整代码模板。

用途：
- 当使用 PPTX 模式生成页面时，按需读取对应类型的代码模式
- 确保每种页面的视觉层级、间距、字号符合设计规范

---

## 通用约定

- 画布：`LAYOUT_16x9` = 10" × 5.625"
- 坐标单位：英寸
- 所有函数签名为 `createSlide(pres, theme, data)`
- 使用 `theme` 对象获取颜色、字体、圆角
- 阴影对象每次调用创建新实例

---

## 1. cover（封面页）

### 字号层级

| 元素 | 字号(pt) | 说明 |
|------|---------|------|
| 主标题 | 44–60 | 最大、最醒目 |
| 副标题 | 20–28 | 明显小于主标题 |
| 日期/机构 | 14–16 | 最小，弱化 |

### 布局选项

**hero-left（左文右图）**

```
|  主标题              |                 |
|  副标题              |   [装饰图形]     |
|  日期 / 机构         |                 |
```

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  // 左侧装饰条
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.08, h: 5.625,
    fill: { color: theme.primary },
  });

  // 主标题
  slide.addText(data.title, {
    x: 1.0, y: 1.5, w: 5.0, h: 1.2,
    fontSize: 48, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "middle",
  });

  // 副标题
  slide.addText(data.subtitle || "", {
    x: 1.0, y: 2.8, w: 5.0, h: 0.6,
    fontSize: 20, fontFace: theme.fontCN,
    color: theme.textSecondary, align: "left", valign: "top",
  });

  // 日期/机构
  slide.addText(data.meta || "", {
    x: 1.0, y: 4.2, w: 5.0, h: 0.4,
    fontSize: 14, fontFace: theme.fontCN,
    color: theme.textMuted, align: "left", valign: "top",
  });

  // 右侧装饰圆
  slide.addShape(pres.shapes.OVAL, {
    x: 6.8, y: 1.0, w: 2.5, h: 2.5,
    fill: { color: theme.primary, transparency: 85 },
  });
  slide.addShape(pres.shapes.OVAL, {
    x: 7.5, y: 2.8, w: 2.0, h: 2.0,
    fill: { color: theme.accent, transparency: 88 },
  });

  return slide;
}
```

**hero-right（右文左图）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  // 左侧装饰
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 4.5, h: 5.625,
    fill: { color: theme.primary, transparency: 92 },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.08, h: 5.625,
    fill: { color: theme.accent },
  });

  // 主标题（右侧）
  slide.addText(data.title, {
    x: 5.0, y: 1.5, w: 4.5, h: 1.2,
    fontSize: 44, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "middle",
  });

  slide.addText(data.subtitle || "", {
    x: 5.0, y: 2.9, w: 4.5, h: 0.6,
    fontSize: 20, fontFace: theme.fontCN,
    color: theme.textSecondary, align: "left",
  });

  slide.addText(data.meta || "", {
    x: 5.0, y: 4.2, w: 4.5, h: 0.4,
    fontSize: 14, fontFace: theme.fontCN,
    color: theme.textMuted, align: "left",
  });

  return slide;
}
```

**editorial-cover（杂志封面）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.primary };

  // 底部白色区域
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 3.5, w: 10, h: 2.125,
    fill: { color: "ffffff" },
  });

  // 大标题
  slide.addText(data.title, {
    x: 0.8, y: 1.0, w: 8.4, h: 2.0,
    fontSize: 56, fontFace: theme.fontCN, bold: true,
    color: "ffffff", align: "left", valign: "bottom",
  });

  // 副标题
  slide.addText(data.subtitle || "", {
    x: 0.8, y: 3.8, w: 8.4, h: 0.6,
    fontSize: 18, fontFace: theme.fontCN,
    color: theme.textSecondary, align: "left",
  });

  // 底部信息
  slide.addText(data.meta || "", {
    x: 0.8, y: 4.8, w: 8.4, h: 0.4,
    fontSize: 12, fontFace: theme.fontEN,
    color: theme.textMuted, align: "left",
  });

  return slide;
}
```

---

## 2. agenda（目录页）

### 字号层级

| 元素 | 字号(pt) | 说明 |
|------|---------|------|
| 页面标题 | 32–36 | "目录"/"议程" |
| 序号 | 24–28 | 加粗、主题色 |
| 章节标题 | 18–22 | 清晰可读 |
| 章节描述 | 12–14 | 弱化 |

### 布局选项

**agenda-columns（双列目录）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  // 标题
  slide.addText("目录", {
    x: 0.5, y: 0.3, w: 9.0, h: 0.7,
    fontSize: 32, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left",
  });

  // 分割线
  slide.addShape(pres.shapes.LINE, {
    x: 0.5, y: 1.1, w: 9.0, h: 0,
    line: { color: theme.border, width: 1 },
  });

  // 双列布局
  const items = data.items || [];
  const colW = 4.2;
  const startY = 1.5;
  const itemH = 0.9;

  items.forEach((item, i) => {
    const col = i < Math.ceil(items.length / 2) ? 0 : 1;
    const row = col === 0 ? i : i - Math.ceil(items.length / 2);
    const x = 0.5 + col * (colW + 0.6);
    const y = startY + row * (itemH + 0.15);

    // 序号
    slide.addText(String(i + 1).padStart(2, "0"), {
      x: x, y: y, w: 0.6, h: itemH,
      fontSize: 24, fontFace: theme.fontNum, bold: true,
      color: theme.primary, align: "center", valign: "middle",
    });

    // 标题
    slide.addText(item.title, {
      x: x + 0.7, y: y, w: colW - 0.7, h: itemH * 0.6,
      fontSize: 18, fontFace: theme.fontCN, bold: true,
      color: theme.textPrimary, align: "left", valign: "middle",
    });

    // 描述
    if (item.desc) {
      slide.addText(item.desc, {
        x: x + 0.7, y: y + itemH * 0.5, w: colW - 0.7, h: itemH * 0.4,
        fontSize: 12, fontFace: theme.fontCN,
        color: theme.textMuted, align: "left", valign: "top",
      });
    }
  });

  // 页码
  slide.addText("2", {
    x: 9.2, y: 5.1, w: 0.5, h: 0.3,
    fontSize: 10, fontFace: theme.fontEN,
    color: theme.textMuted, align: "center", valign: "middle",
  });

  return slide;
}
```

**agenda-cards（卡片目录）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  slide.addText("议程", {
    x: 0.5, y: 0.3, w: 9.0, h: 0.7,
    fontSize: 32, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left",
  });

  const items = data.items || [];
  const cardW = (9.0 - (items.length - 1) * 0.2) / items.length;

  items.forEach((item, i) => {
    const x = 0.5 + i * (cardW + 0.2);
    const y = 1.5;

    // 卡片背景
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: x, y: y, w: cardW, h: 3.2,
      fill: { color: theme.light },
      rectRadius: theme.cornerMedium,
      shadow: { type: "outer", color: "000000", blur: 4, offset: 2, angle: 135, opacity: 0.08 },
    });

    // 序号
    slide.addText(String(i + 1).padStart(2, "0"), {
      x: x, y: y + 0.3, w: cardW, h: 0.6,
      fontSize: 28, fontFace: theme.fontNum, bold: true,
      color: theme.primary, align: "center", valign: "middle",
    });

    // 标题
    slide.addText(item.title, {
      x: x + 0.2, y: y + 1.2, w: cardW - 0.4, h: 0.8,
      fontSize: 16, fontFace: theme.fontCN, bold: true,
      color: theme.textPrimary, align: "center", valign: "top",
    });
  });

  return slide;
}
```

---

## 3. section（章节页）

### 字号层级

| 元素 | 字号(pt) | 说明 |
|------|---------|------|
| 章节序号 | 72–96 | 最大、加粗、主题色或半透明 |
| 章节标题 | 36–44 | 加粗 |
| 引导文字 | 16–18 | 弱化、可选 |

### 布局选项

**contrast-band（对比章节页）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  // 左侧色块
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 3.5, h: 5.625,
    fill: { color: theme.primary },
  });

  // 大序号
  slide.addText(String(data.num || "01").padStart(2, "0"), {
    x: 0.3, y: 1.5, w: 2.9, h: 1.5,
    fontSize: 80, fontFace: theme.fontNum, bold: true,
    color: "ffffff", align: "center", valign: "middle",
  });

  // 章节标题
  slide.addText(data.title, {
    x: 4.0, y: 2.0, w: 5.5, h: 1.0,
    fontSize: 36, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "middle",
  });

  // 引导文字
  if (data.intro) {
    slide.addText(data.intro, {
      x: 4.0, y: 3.2, w: 5.5, h: 0.5,
      fontSize: 16, fontFace: theme.fontCN,
      color: theme.textSecondary, align: "left",
    });
  }

  return slide;
}
```

**statement-break（观点章节页）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  // 顶部强调线
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 1.8, w: 1.5, h: 0.06,
    fill: { color: theme.accent },
  });

  // 核心观点
  slide.addText(data.title, {
    x: 0.8, y: 2.2, w: 8.4, h: 1.5,
    fontSize: 36, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "top",
  });

  // 序号（右下角）
  slide.addText(String(data.num || "01").padStart(2, "0"), {
    x: 8.0, y: 4.5, w: 1.5, h: 0.8,
    fontSize: 48, fontFace: theme.fontNum, bold: true,
    color: theme.primary, transparency: 80, align: "right", valign: "bottom",
  });

  return slide;
}
```

---

## 4. title-bullets（标题要点页）

### 字号层级

| 元素 | 字号(pt) | 说明 |
|------|---------|------|
| 页面标题 | 28–32 | 加粗、主题色或主文字色 |
| 要点项 | 16–18 | 常规字重 |
| 注释/来源 | 10–12 | 弱化 |

### 布局选项

**evidence-split（标题证据分栏）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  // 标题栏
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 0.4, w: 9.0, h: 0.06,
    fill: { color: theme.primary },
  });
  slide.addText(data.title, {
    x: 0.5, y: 0.6, w: 9.0, h: 0.7,
    fontSize: 28, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "middle",
  });

  // 要点列表
  const bullets = data.bullets || [];
  const textItems = bullets.map((b, i) => ({
    text: b,
    options: { bullet: true, breakLine: i < bullets.length - 1, fontSize: 16, fontFace: theme.fontCN, color: theme.textPrimary, paraSpaceAfter: 8 },
  }));

  slide.addText(textItems, {
    x: 0.5, y: 1.6, w: 5.0, h: 3.5,
    valign: "top",
  });

  // 右侧证据区（如数据卡片）
  if (data.evidence) {
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: 6.0, y: 1.6, w: 3.5, h: 3.5,
      fill: { color: theme.light },
      rectRadius: theme.cornerMedium,
    });
    slide.addText(data.evidence, {
      x: 6.2, y: 1.8, w: 3.1, h: 3.1,
      fontSize: 14, fontFace: theme.fontCN,
      color: theme.textSecondary, align: "left", valign: "top",
    });
  }

  // 页码
  slide.addText(String(data.pageNum || ""), {
    x: 9.2, y: 5.1, w: 0.5, h: 0.3,
    fontSize: 10, fontFace: theme.fontEN,
    color: theme.textMuted, align: "center", valign: "middle",
  });

  return slide;
}
```

---

## 5. two-column（双栏页）

### 布局选项

**narrative-split（叙事双栏）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  // 标题
  slide.addText(data.title, {
    x: 0.5, y: 0.3, w: 9.0, h: 0.7,
    fontSize: 28, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "middle",
  });
  slide.addShape(pres.shapes.LINE, {
    x: 0.5, y: 1.1, w: 9.0, h: 0,
    line: { color: theme.border, width: 1 },
  });

  // 左栏（文字）
  slide.addText(data.leftContent || "", {
    x: 0.5, y: 1.5, w: 4.2, h: 3.5,
    fontSize: 15, fontFace: theme.fontCN,
    color: theme.textPrimary, align: "left", valign: "top",
  });

  // 右栏（图片/图表）
  if (data.rightImage) {
    slide.addImage({
      path: data.rightImage, x: 5.2, y: 1.5, w: 4.3, h: 3.5,
      sizing: { type: "contain", w: 4.3, h: 3.5 },
    });
  }

  slide.addText(String(data.pageNum || ""), {
    x: 9.2, y: 5.1, w: 0.5, h: 0.3,
    fontSize: 10, fontFace: theme.fontEN,
    color: theme.textMuted, align: "center", valign: "middle",
  });

  return slide;
}
```

---

## 6. comparison（对比页）

### 布局选项

**card-contrast（卡片对比）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  // 标题
  slide.addText(data.title, {
    x: 0.5, y: 0.3, w: 9.0, h: 0.7,
    fontSize: 28, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "middle",
  });

  const cardW = 4.0;
  const cardH = 3.5;
  const cardY = 1.5;

  // 左卡片
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: 0.5, y: cardY, w: cardW, h: cardH,
    fill: { color: theme.light },
    rectRadius: theme.cornerMedium,
    shadow: { type: "outer", color: "000000", blur: 4, offset: 2, angle: 135, opacity: 0.08 },
  });
  slide.addText(data.leftTitle || "A", {
    x: 0.7, y: cardY + 0.2, w: cardW - 0.4, h: 0.5,
    fontSize: 20, fontFace: theme.fontCN, bold: true,
    color: theme.primary, align: "center", valign: "middle",
  });
  slide.addText(data.leftContent || "", {
    x: 0.7, y: cardY + 0.9, w: cardW - 0.4, h: cardH - 1.2,
    fontSize: 14, fontFace: theme.fontCN,
    color: theme.textPrimary, align: "left", valign: "top",
  });

  // VS 标记
  slide.addText("VS", {
    x: 4.5, y: cardY + cardH / 2 - 0.25, w: 1.0, h: 0.5,
    fontSize: 18, fontFace: theme.fontEN, bold: true,
    color: theme.accent, align: "center", valign: "middle",
  });

  // 右卡片
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: 5.5, y: cardY, w: cardW, h: cardH,
    fill: { color: theme.light },
    rectRadius: theme.cornerMedium,
    shadow: { type: "outer", color: "000000", blur: 4, offset: 2, angle: 135, opacity: 0.08 },
  });
  slide.addText(data.rightTitle || "B", {
    x: 5.7, y: cardY + 0.2, w: cardW - 0.4, h: 0.5,
    fontSize: 20, fontFace: theme.fontCN, bold: true,
    color: theme.accent, align: "center", valign: "middle",
  });
  slide.addText(data.rightContent || "", {
    x: 5.7, y: cardY + 0.9, w: cardW - 0.4, h: cardH - 1.2,
    fontSize: 14, fontFace: theme.fontCN,
    color: theme.textPrimary, align: "left", valign: "top",
  });

  slide.addText(String(data.pageNum || ""), {
    x: 9.2, y: 5.1, w: 0.5, h: 0.3,
    fontSize: 10, fontFace: theme.fontEN,
    color: theme.textMuted, align: "center", valign: "middle",
  });

  return slide;
}
```

---

## 7. timeline（时间线页）

### 布局选项

**milestone-ribbon（里程碑轴）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  slide.addText(data.title, {
    x: 0.5, y: 0.3, w: 9.0, h: 0.7,
    fontSize: 28, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "middle",
  });

  const items = data.items || [];
  const lineY = 2.8;
  const startX = 0.8;
  const endX = 9.2;
  const gap = items.length > 1 ? (endX - startX) / (items.length - 1) : 0;

  // 时间轴线
  slide.addShape(pres.shapes.LINE, {
    x: startX, y: lineY, w: endX - startX, h: 0,
    line: { color: theme.primary, width: 2 },
  });

  items.forEach((item, i) => {
    const x = startX + i * gap;

    // 节点圆
    slide.addShape(pres.shapes.OVAL, {
      x: x - 0.12, y: lineY - 0.12, w: 0.24, h: 0.24,
      fill: { color: theme.primary },
    });

    // 上方时间
    slide.addText(item.time || "", {
      x: x - 0.5, y: lineY - 0.9, w: 1.0, h: 0.5,
      fontSize: 14, fontFace: theme.fontEN, bold: true,
      color: theme.primary, align: "center", valign: "bottom",
    });

    // 下方事件
    slide.addText(item.event || "", {
      x: x - 0.6, y: lineY + 0.3, w: 1.2, h: 1.0,
      fontSize: 12, fontFace: theme.fontCN,
      color: theme.textPrimary, align: "center", valign: "top",
    });
  });

  slide.addText(String(data.pageNum || ""), {
    x: 9.2, y: 5.1, w: 0.5, h: 0.3,
    fontSize: 10, fontFace: theme.fontEN,
    color: theme.textMuted, align: "center", valign: "middle",
  });

  return slide;
}
```

---

## 8. table（表格页）

### 布局选项

**executive-grid（管理层表格）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  slide.addText(data.title, {
    x: 0.5, y: 0.3, w: 9.0, h: 0.7,
    fontSize: 28, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "middle",
  });

  const rows = data.rows || [];
  const headerRow = rows[0] || [];
  const colCount = headerRow.length;
  const colW = 8.5 / colCount;

  // 构建表格数据
  const tableData = rows.map((row, ri) =>
    row.map((cell, ci) => ({
      text: String(cell),
      options: {
        fontSize: ri === 0 ? 14 : 13,
        fontFace: theme.fontCN,
        bold: ri === 0,
        color: ri === 0 ? "ffffff" : theme.textPrimary,
        fill: { color: ri === 0 ? theme.primary : (ri % 2 === 0 ? theme.light : "ffffff") },
        align: "center", valign: "middle",
        border: { pt: 0.5, color: theme.border },
      },
    }))
  );

  slide.addTable(tableData, {
    x: 0.75, y: 1.3, w: 8.5,
    colW: Array(colCount).fill(colW),
    rowH: [0.5].concat(Array(rows.length - 1).fill(0.4)),
  });

  slide.addText(String(data.pageNum || ""), {
    x: 9.2, y: 5.1, w: 0.5, h: 0.3,
    fontSize: 10, fontFace: theme.fontEN,
    color: theme.textMuted, align: "center", valign: "middle",
  });

  return slide;
}
```

---

## 9. chart（图表页）

### 布局选项

**headline-data（大结论图表）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  // 结论标题
  slide.addText(data.title, {
    x: 0.5, y: 0.3, w: 9.0, h: 0.7,
    fontSize: 28, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "middle",
  });

  // 图表
  const chartType = data.kind === "line" ? pres.charts.LINE
    : data.kind === "pie" ? pres.charts.PIE
    : pres.charts.BAR;

  slide.addChart(chartType, (data.series || []).map(s => ({
    name: s.name, labels: data.categories || [], values: s.values,
  })), {
    x: 0.5, y: 1.2, w: 6.0, h: 3.8,
    barDir: "col",
    chartColors: [theme.primary, theme.accent, theme.secondary],
    catAxisLabelColor: theme.textSecondary,
    valAxisLabelColor: theme.textSecondary,
    valGridLine: { color: theme.border, size: 0.5 },
    catGridLine: { style: "none" },
    showValue: true,
    dataLabelPosition: "outEnd",
    dataLabelColor: theme.textPrimary,
    showLegend: (data.series || []).length > 1,
  });

  // 右侧结论
  if (data.conclusion) {
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: 6.8, y: 1.5, w: 2.8, h: 2.5,
      fill: { color: theme.light },
      rectRadius: theme.cornerMedium,
    });
    slide.addText(data.conclusion, {
      x: 7.0, y: 1.7, w: 2.4, h: 2.1,
      fontSize: 14, fontFace: theme.fontCN,
      color: theme.textSecondary, align: "left", valign: "top",
    });
  }

  slide.addText(String(data.pageNum || ""), {
    x: 9.2, y: 5.1, w: 0.5, h: 0.3,
    fontSize: 10, fontFace: theme.fontEN,
    color: theme.textMuted, align: "center", valign: "middle",
  });

  return slide;
}
```

---

## 10. quote（金句页）

### 布局选项

**pull-quote（金句页）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  // 大引号装饰
  slide.addText("“", {
    x: 0.5, y: 0.8, w: 1.5, h: 1.5,
    fontSize: 120, fontFace: theme.fontEN,
    color: theme.primary, transparency: 80,
    align: "left", valign: "top",
  });

  // 金句正文
  slide.addText(data.quote, {
    x: 1.0, y: 1.8, w: 8.0, h: 2.0,
    fontSize: 24, fontFace: theme.fontCN, italic: true,
    color: theme.textPrimary, align: "left", valign: "top",
  });

  // 引用来源
  if (data.author) {
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 1.0, y: 4.0, w: 0.8, h: 0.04,
      fill: { color: theme.accent },
    });
    slide.addText(`—— ${data.author}`, {
      x: 1.0, y: 4.2, w: 8.0, h: 0.5,
      fontSize: 14, fontFace: theme.fontCN,
      color: theme.textSecondary, align: "left",
    });
  }

  return slide;
}
```

---

## 11. image-text（图文页）

### 布局选项

**media-right-focus（右图说明）**

```javascript
function createSlide(pres, theme, data) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  slide.addText(data.title, {
    x: 0.5, y: 0.3, w: 9.0, h: 0.7,
    fontSize: 28, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "middle",
  });

  // 左侧文字
  slide.addText(data.content || "", {
    x: 0.5, y: 1.3, w: 4.5, h: 3.5,
    fontSize: 15, fontFace: theme.fontCN,
    color: theme.textPrimary, align: "left", valign: "top",
  });

  // 右侧图片
  if (data.image) {
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: 5.5, y: 1.3, w: 4.0, h: 3.5,
      fill: { color: theme.light },
      rectRadius: theme.cornerMedium,
    });
    slide.addImage({
      path: data.image, x: 5.5, y: 1.3, w: 4.0, h: 3.5,
      sizing: { type: "contain", w: 4.0, h: 3.5 },
    });
  }

  slide.addText(String(data.pageNum || ""), {
    x: 9.2, y: 5.1, w: 0.5, h: 0.3,
    fontSize: 10, fontFace: theme.fontEN,
    color: theme.textMuted, align: "center", valign: "middle",
  });

  return slide;
}
```

---

## 扩展页面类型

以下扩展类型按需使用，与基础类型共存在同一项目中：

| 扩展 type | 说明 | 对应代码模式 |
|-----------|------|-------------|
| `toc` | 详细目录 | 类似 agenda，支持更多层级 |
| `three-column` | 三栏对比 | 三等分列布局 |
| `pros-cons` | 优劣势分析 | 类似 comparison，带图标标记 |
| `cta` | 行动号召 | 大标题 + 按钮/联系信息 |
| `thanks` | 致谢页 | 居中大文字 + 联系方式 |
| `stat-highlight` | 数据突出 | 大数字 + 标签 |
| `kpi-grid` | KPI 网格 | 2x2 或 2x3 指标卡片 |
| `flow-diagram` | 流程图 | 方块 + 箭头连接 |
| `process-steps` | 步骤展示 | 编号步骤 + 描述 |
| `code` | 代码展示 | 等宽字体代码块 |
| `roadmap` | 路线图 | 横向时间线 + 里程碑 |
