#!/usr/bin/env node

/**
 * init_project.js — 初始化 PPTX 项目目录结构
 *
 * 用法：
 *   node init_project.js <project_name>
 *
 * 生成：
 *   <project_name>/
 *     slides/
 *       theme.js       — 默认主题
 *       slide_01.js    — 封面页模板
 *       slide_02.js    — 目录页模板
 *     html/            — HTML 预览和 HTML-to-PPTX 源文件
 *     output/          — 编译输出目录
 *     deck.json        — 内容数据源
 */

const fs = require("fs");
const path = require("path");

const projectName = process.argv[2];

function usage() {
  console.log(`
用法:
  node scripts/init_project.js <项目名称>

生成:
  <项目名称>/
    deck.json
    slides/theme.js
    slides/slide_01.js
    slides/slide_02.js
    html/
    output/
`);
}

if (!projectName || projectName === "--help" || projectName === "-h") {
  usage();
  process.exit(projectName ? 0 : 1);
}

const projectDir = path.resolve(projectName);
const slidesDir = path.join(projectDir, "slides");
const htmlDir = path.join(projectDir, "html");
const outputDir = path.join(projectDir, "output");
const outputSlug = path.basename(projectDir).replace(/[^a-zA-Z0-9\u4e00-\u9fa5_-]+/g, "-");

// 创建目录
[projectDir, slidesDir, htmlDir, outputDir].forEach(dir => {
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
    console.log(`📁 创建目录: ${dir}`);
  }
});

// 默认主题文件
const themeContent = `// 主题配置 — 根据场景修改颜色和字体
// 参考: references/design-system-pptx.md

module.exports = {
  // 主色系
  primary: "006d9a",       // 智慧蓝
  accent: "c00000",        // 深红
  secondary: "64748b",     // 灰色
  bg: "ffffff",            // 页面背景
  light: "f8fafc",         // 浅色背景

  // 文字色
  textPrimary: "0f172a",
  textSecondary: "475569",
  textMuted: "94a3b8",

  // 线条/边框
  border: "e2e8f0",
  divider: "cbd5e1",

  // 字体
  fontCN: "Microsoft YaHei",
  fontEN: "Arial",
  fontNum: "Oswald",

  // 风格: "sharp" | "soft" | "rounded" | "pill"
  style: "soft",
  cornerSmall: 0.05,
  cornerMedium: 0.1,
  cornerLarge: 0.15,

  // 间距
  pageMargin: 0.5,
  elementGap: 0.2,
  blockGap: 0.4,
};
`;

fs.writeFileSync(path.join(slidesDir, "theme.js"), themeContent);
console.log(`🎨 创建主题: slides/theme.js`);

// 封面页模板
const slide01Content = `// 封面页
module.exports = function createSlide(pres, theme) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  // 左侧装饰条
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.08, h: 5.625,
    fill: { color: theme.primary },
  });

  // 主标题
  slide.addText("演示文稿标题", {
    x: 1.0, y: 1.5, w: 5.0, h: 1.2,
    fontSize: 48, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left", valign: "middle",
  });

  // 副标题
  slide.addText("副标题 / 演讲者", {
    x: 1.0, y: 2.8, w: 5.0, h: 0.6,
    fontSize: 20, fontFace: theme.fontCN,
    color: theme.textSecondary, align: "left", valign: "top",
  });

  // 日期
  slide.addText(new Date().toISOString().split("T")[0], {
    x: 1.0, y: 4.2, w: 5.0, h: 0.4,
    fontSize: 14, fontFace: theme.fontEN,
    color: theme.textMuted, align: "left",
  });

  // 右侧装饰
  slide.addShape(pres.shapes.OVAL, {
    x: 6.8, y: 1.0, w: 2.5, h: 2.5,
    fill: { color: theme.primary, transparency: 85 },
  });

  return slide;
};
`;

fs.writeFileSync(path.join(slidesDir, "slide_01.js"), slide01Content);
console.log(`📑 创建页面: slides/slide_01.js (封面)`);

// 目录页模板
const slide02Content = `// 目录页
module.exports = function createSlide(pres, theme) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };

  slide.addText("目录", {
    x: 0.5, y: 0.3, w: 9.0, h: 0.7,
    fontSize: 32, fontFace: theme.fontCN, bold: true,
    color: theme.textPrimary, align: "left",
  });

  slide.addShape(pres.shapes.LINE, {
    x: 0.5, y: 1.1, w: 9.0, h: 0,
    line: { color: theme.border, width: 1 },
  });

  const sections = [
    { title: "第一章节", desc: "章节描述" },
    { title: "第二章节", desc: "章节描述" },
    { title: "第三章节", desc: "章节描述" },
  ];

  sections.forEach((item, i) => {
    const y = 1.5 + i * 1.1;

    slide.addText(String(i + 1).padStart(2, "0"), {
      x: 0.5, y: y, w: 0.6, h: 0.8,
      fontSize: 24, fontFace: theme.fontNum, bold: true,
      color: theme.primary, align: "center", valign: "middle",
    });

    slide.addText(item.title, {
      x: 1.3, y: y, w: 4.0, h: 0.5,
      fontSize: 18, fontFace: theme.fontCN, bold: true,
      color: theme.textPrimary, align: "left", valign: "middle",
    });

    slide.addText(item.desc, {
      x: 1.3, y: y + 0.5, w: 4.0, h: 0.3,
      fontSize: 12, fontFace: theme.fontCN,
      color: theme.textMuted, align: "left",
    });
  });

  // 页码
  slide.addText("2", {
    x: 9.2, y: 5.1, w: 0.5, h: 0.3,
    fontSize: 10, fontFace: theme.fontEN,
    color: theme.textMuted, align: "center", valign: "middle",
  });

  return slide;
};
`;

fs.writeFileSync(path.join(slidesDir, "slide_02.js"), slide02Content);
console.log(`📑 创建页面: slides/slide_02.js (目录)`);

// deck.json 模板
const deckJsonContent = {
  meta: {
    title: projectName,
    theme: "business-clean",
    template: "business-briefing",
    archetype: "general-briefing",
    ratio: "16:9",
    mode: "pptx",
  },
  slides: [
    { id: "slide-01", label: "封面", type: "cover", layoutVariant: "hero-left", components: [] },
    { id: "slide-02", label: "目录", type: "agenda", layoutVariant: "agenda-columns", components: [] },
  ],
};

fs.writeFileSync(
  path.join(projectDir, "deck.json"),
  JSON.stringify(deckJsonContent, null, 2)
);
console.log(`📋 创建数据源: deck.json`);

console.log("\n" + "━".repeat(50));
console.log(`✅ 项目初始化完成: ${projectDir}`);
console.log("\n下一步:");
console.log(`  1. 编辑 slides/theme.js — 选择配色主题`);
console.log(`  2. 编辑 slides/slide_01.js, slide_02.js — 修改内容`);
console.log(`  3. 添加更多 slide_03.js, slide_04.js ...`);
console.log(`  4. 运行编译:`);
console.log(`     node scripts/compile.js --dir ${path.join(projectDir, "slides")} --out ${path.join(projectDir, "output", `${outputSlug}.pptx`)}`);
console.log("━".repeat(50));
