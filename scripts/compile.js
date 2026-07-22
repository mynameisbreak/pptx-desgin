#!/usr/bin/env node

/**
 * compile.js — PPTX 编译脚本
 *
 * 将 slides/ 目录下的每页 JS 文件编译为一个完整的 .pptx 文件。
 * 自动叠加基础模版（底图 + 标题栏），除非 slide 设置 skipTemplate: true。
 *
 * 用法：
 *   node compile.js [--dir <slides_dir>] [--out <output_path>]
 *
 * 目录结构：
 *   project/
 *     slides/
 *       theme.js          — 主题定义（导出 theme 对象）
 *       slide_01.js        — 第1页
 *       deck.json          — 内容数据（可选，提供 title/label）
 *     output/
 *       deck.pptx          — 编译输出
 *
 * slide_NN.js 导出格式：
 *   方式1（函数）：module.exports = function createSlide(pres, theme) { ... }
 *   方式2（对象）：module.exports = {
 *     createSlide(pres, theme) { ... },
 *     meta: { title: "页面标题", number: "01", skipImages: false, skipTemplate: false }
 *   }
 */

const pptxgen = require("pptxgenjs");
const fs = require("fs");
const path = require("path");
const JSZip = require("jszip");
const { applyBaseTemplate } = require("./base-template");

const SLIDE_W_IN = 40 / 3;
const SLIDE_H_IN = 7.5;
const LEGACY_W_IN = 10;
const LEGACY_TO_WIDE_SCALE = SLIDE_W_IN / LEGACY_W_IN;
const TEXT_WIDTH_BUFFER = 0.35;

function clamp(value, min, max) {
  return Math.max(min, Math.min(max, value));
}

// ─── 参数解析 ───
function parseArgs() {
  const args = process.argv.slice(2);
  const opts = {
    dir: "./slides",
    out: "./output/deck.pptx",
    allowPartial: false,
  };
  for (let i = 0; i < args.length; i++) {
    if (args[i] === "--dir" && args[i + 1]) {
      opts.dir = args[i + 1];
      i++;
    } else if (args[i] === "--out" && args[i + 1]) {
      opts.out = args[i + 1];
      i++;
    } else if (args[i] === "--allow-partial") {
      opts.allowPartial = true;
    }
  }
  return opts;
}

// ─── 默认主题 ───
const DEFAULT_THEME = {
  primary: "006d9a",
  accent: "c00000",
  secondary: "64748b",
  bg: "ffffff",
  light: "f8fafc",
  textPrimary: "0f172a",
  textSecondary: "475569",
  textMuted: "94a3b8",
  border: "e2e8f0",
  divider: "cbd5e1",
  fontCN: "Microsoft YaHei",
  fontEN: "Arial",
  fontNum: "Oswald",
  style: "soft",
  cornerSmall: 0.05,
  cornerMedium: 0.1,
  cornerLarge: 0.15,
  pageMargin: 0.5,
  elementGap: 0.2,
  blockGap: 0.4,
};

function scaleNumber(value, scale = LEGACY_TO_WIDE_SCALE) {
  return Number.isFinite(value) ? value * scale : value;
}

function scaleMargin(value) {
  if (Array.isArray(value)) return value.map(item => scaleNumber(item));
  return scaleNumber(value);
}

function scaleTextRuns(runs) {
  if (!Array.isArray(runs)) return runs;
  return runs.map(run => ({
    ...run,
    options: run && run.options ? scaleOptions(run.options) : run.options,
  }));
}

function scaleOptions(options) {
  if (!options || typeof options !== "object") return options;
  const scaled = { ...options };
  ["x", "y", "w", "h", "r", "radius", "rectRadius"].forEach(key => {
    if (key in scaled) scaled[key] = scaleNumber(scaled[key]);
  });
  if ("fontSize" in scaled) scaled.fontSize = scaleNumber(scaled.fontSize);
  if ("lineSpacing" in scaled) scaled.lineSpacing = scaleNumber(scaled.lineSpacing);
  if ("paraSpaceAfterPt" in scaled) scaled.paraSpaceAfterPt = scaleNumber(scaled.paraSpaceAfterPt);
  if ("paraSpaceBeforePt" in scaled) scaled.paraSpaceBeforePt = scaleNumber(scaled.paraSpaceBeforePt);
  if ("margin" in scaled) scaled.margin = scaleMargin(scaled.margin);
  if (scaled.line && typeof scaled.line === "object") {
    scaled.line = { ...scaled.line };
    if ("width" in scaled.line) scaled.line.width = scaleNumber(scaled.line.width);
    if ("pt" in scaled.line) scaled.line.pt = scaleNumber(scaled.line.pt);
  }
  if (scaled.border && typeof scaled.border === "object") {
    scaled.border = { ...scaled.border };
    if ("pt" in scaled.border) scaled.border.pt = scaleNumber(scaled.border.pt);
  }
  if (scaled.shadow && typeof scaled.shadow === "object") {
    scaled.shadow = { ...scaled.shadow };
    ["offset", "blur", "angle", "opacity"].forEach(key => {
      if (key === "offset" || key === "blur") scaled.shadow[key] = scaleNumber(scaled.shadow[key]);
    });
  }
  if (Array.isArray(scaled.colW)) scaled.colW = scaled.colW.map(item => scaleNumber(item));
  if (Array.isArray(scaled.rowH)) scaled.rowH = scaled.rowH.map(item => scaleNumber(item));
  if (scaled.bullet && typeof scaled.bullet === "object") {
    scaled.bullet = { ...scaled.bullet };
    if ("indent" in scaled.bullet) scaled.bullet.indent = scaleNumber(scaled.bullet.indent);
    if ("hanging" in scaled.bullet) scaled.bullet.hanging = scaleNumber(scaled.bullet.hanging);
  }
  return scaled;
}

function expandPlainTextOptions(options) {
  if (!options || typeof options !== "object") return options;
  if (!Number.isFinite(options.x) || !Number.isFinite(options.w) || options.w <= 0) return options;
  if (options.fill || options.shape || options.line || options.border) return options;

  const extra = Math.max(options.w * TEXT_WIDTH_BUFFER, 0.12);
  const align = options.align || "left";
  const expanded = { ...options, w: options.w + extra };

  if (align === "right") {
    expanded.x -= extra;
  } else if (align === "center") {
    expanded.x -= extra / 2;
  }

  if (expanded.x < 0) {
    expanded.w += expanded.x;
    expanded.x = 0;
  }
  if (expanded.x + expanded.w > SLIDE_W_IN) {
    expanded.w = SLIDE_W_IN - expanded.x;
  }

  return expanded;
}

function wrapLegacyCoordinateSlide(slide) {
  const methodNames = [
    "addText",
    "addImage",
    "addShape",
    "addTable",
    "addChart",
  ];

  methodNames.forEach(name => {
    if (typeof slide[name] !== "function") return;
    const original = slide[name].bind(slide);
    slide[name] = (...args) => {
      if (name === "addText") {
        return original(scaleTextRuns(args[0]) || args[0], expandPlainTextOptions(scaleOptions(args[1])));
      }
      if (name === "addTable") {
        const rows = Array.isArray(args[0])
          ? args[0].map(row => Array.isArray(row)
            ? row.map(cell => cell && typeof cell === "object" && cell.options
              ? { ...cell, options: scaleOptions(cell.options) }
              : cell)
            : row)
          : args[0];
        return original(rows, scaleOptions(args[1]));
      }
      return original(...args.slice(0, -1), scaleOptions(args[args.length - 1]));
    };
  });

  return slide;
}

// ─── 加载主题 ───
async function patchPptxTextBehavior(outputPath) {
  const zip = await JSZip.loadAsync(fs.readFileSync(outputPath));
  const files = Object.keys(zip.files);
  await Promise.all(files.map(async fileName => {
    const file = zip.file(fileName);
    if (!file || !/^ppt\/slides\/slide\d+\.xml$/.test(fileName)) return;
    const xml = await file.async("string");
    let patched = xml.replace(/<a:bodyPr([^>]*)>([\s\S]*?)<\/a:bodyPr>/g, (match, attrs, inner) => {
      if (/<a:(?:noAutofit|normAutofit|spAutoFit)\b/.test(inner)) return match;
      return `<a:bodyPr${attrs}>${inner}<a:noAutofit/></a:bodyPr>`;
    });
    patched = patched.replace(/<a:p\b[\s\S]*?<\/a:p>/g, paragraph => {
      return paragraph.replace(
        /<a:lnSpc>\s*<a:spcPts val="(\d+)"\/>\s*<\/a:lnSpc>/g,
        (match, value) => {
          const fontMatch = paragraph.match(/<a:(?:rPr|defRPr)\b[^>]*\bsz="(\d+)"/);
          const fontSize = fontMatch ? Number(fontMatch[1]) : 0;
          const multiple = fontSize > 0 ? clamp(Number(value) / fontSize, 0.8, 2.5) : 1;
          return `<a:lnSpc><a:spcPct val="${Math.round(multiple * 100000)}"/></a:lnSpc>`;
        }
      );
    });
    zip.file(fileName, patched);
  }));
  const buffer = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  fs.writeFileSync(outputPath, buffer);
}

function loadTheme(slidesDir) {
  const themePath = path.join(slidesDir, "theme.js");
  if (fs.existsSync(themePath)) {
    try {
      const customTheme = require(themePath);
      return { ...DEFAULT_THEME, ...customTheme };
    } catch (e) {
      console.warn(`⚠️  加载主题失败 (${themePath})，使用默认主题: ${e.message}`);
    }
  }
  return DEFAULT_THEME;
}

// ─── 加载 deck.json（获取页面标题） ───
function loadDeckJson(slidesDir) {
  const deckPath = path.join(slidesDir, "..", "deck.json");
  if (fs.existsSync(deckPath)) {
    try {
      return JSON.parse(fs.readFileSync(deckPath, "utf-8"));
    } catch (_) { /* ignore */ }
  }
  return null;
}

// ─── 发现并排序 slide 文件 ───
function findSlides(slidesDir) {
  if (!fs.existsSync(slidesDir)) {
    console.error(`❌ 目录不存在: ${slidesDir}`);
    process.exit(1);
  }

  const files = fs.readdirSync(slidesDir)
    .filter(f => /^slide[_-]\d+\.js$/.test(f) || /^s\d+\.js$/.test(f))
    .sort((a, b) => {
      const na = parseInt(a.match(/\d+/)[0], 10);
      const nb = parseInt(b.match(/\d+/)[0], 10);
      return na - nb;
    });

  if (files.length === 0) {
    console.error(`❌ 未找到 slide 文件 (${slidesDir}/slide_01.js, slide_02.js, ...)`);
    process.exit(1);
  }

  return files;
}

// ─── 主编译流程 ───
function compile() {
  const opts = parseArgs();
  const slidesDir = path.resolve(opts.dir);
  const outputPath = path.resolve(opts.out);

  console.log("━".repeat(50));
  console.log("📋 PPTX 编译器 v3.0");
  console.log("━".repeat(50));
  console.log(`📁 Slides 目录: ${slidesDir}`);
  console.log(`📄 输出路径: ${outputPath}`);

  // 1. 加载主题
  const theme = loadTheme(slidesDir);
  console.log(`🎨 主题: primary=${theme.primary} style=${theme.style}`);

  // 2. 加载 deck.json（可选）
  const deck = loadDeckJson(slidesDir);
  const deckSlides = deck ? (deck.slides || []) : [];
  if (deck) {
    console.log(`📋 deck.json: ${deckSlides.length} 页数据`);
  }

  // 3. 发现 slide 文件
  const slideFiles = findSlides(slidesDir);
  console.log(`📑 发现 ${slideFiles.length} 个页面:\n`);

  // 4. 创建演示文稿
  const pres = new pptxgen();
  pres.defineLayout({ name: "PPTX_DESIGN_WIDE", width: SLIDE_W_IN, height: SLIDE_H_IN });
  pres.layout = "PPTX_DESIGN_WIDE";
  const originalAddSlide = pres.addSlide.bind(pres);
  pres.addSlide = (...args) => wrapLegacyCoordinateSlide(originalAddSlide(...args));
  pres.author = "ppt-design";
  pres.title = deck ? (deck.meta && deck.meta.title) || path.basename(outputPath, ".pptx") : path.basename(outputPath, ".pptx");

  // 5. 逐页编译
  let successCount = 0;
  let errorSlides = [];

  slideFiles.forEach((file, index) => {
    const slidePath = path.join(slidesDir, file);
    const pageNum = index + 1;
    const slideIndex = index; // 0-based for deck.json lookup

    try {
      // 清除 require 缓存，支持重复编译
      delete require.cache[require.resolve(slidePath)];

      const mod = require(slidePath);

      // 兼容两种导出格式
      let createSlide, meta;
      if (typeof mod === "function") {
        createSlide = mod;
        meta = {};
      } else if (mod && typeof mod.createSlide === "function") {
        createSlide = mod.createSlide;
        meta = mod.meta || {};
      } else {
        throw new Error(`${file} 未导出 createSlide 函数或 { createSlide, meta } 对象`);
      }

      // 从 deck.json 补充标题信息
      const deckSlide = deckSlides[slideIndex] || {};
      const slideNumber = meta.number || String(pageNum).padStart(2, "0");
      const slideTitle = meta.title || deckSlide.label || "";

      // 调用 createSlide（返回 slide 对象）
      const slide = createSlide(pres, theme);

      // 叠加基础模版（除非 skipTemplate）
      if (!meta.skipTemplate) {
        applyBaseTemplate(slide, pres, theme, {
          number: slideNumber,
          title: slideTitle,
          skipImages: meta.skipImages || false,
        });
      }

      console.log(`  ✅ [${String(pageNum).padStart(2, "0")}] ${file}  ${slideTitle ? "「" + slideTitle + "」" : ""}`);
      successCount++;
    } catch (err) {
      console.error(`  ❌ [${String(pageNum).padStart(2, "0")}] ${file}: ${err.message}`);
      errorSlides.push({ file, error: err.message });
    }
  });

  // 6. 检查编译结果
  console.log("");
  if (successCount === 0) {
    console.error("❌ 所有页面编译失败，无法生成文件");
    process.exit(1);
  }

  if (errorSlides.length > 0) {
    console.warn(`⚠️  ${errorSlides.length} 个页面编译失败:`);
    errorSlides.forEach(s => console.warn(`   - ${s.file}: ${s.error}`));
    console.warn("");
    if (!opts.allowPartial) {
      console.error("Compile failed: output was not written because one or more slides failed. Re-run with --allow-partial only for debugging.");
      process.exit(1);
    }
  }

  // 7. 写入文件
  const outputDir = path.dirname(outputPath);
  if (!fs.existsSync(outputDir)) {
    fs.mkdirSync(outputDir, { recursive: true });
  }

  pres.writeFile({ fileName: outputPath }).then(async () => {
    await patchPptxTextBehavior(outputPath);
    const stats = fs.statSync(outputPath);
    const sizeKB = (stats.size / 1024).toFixed(1);
    console.log("━".repeat(50));
    console.log(`✅ 编译完成: ${outputPath}`);
    console.log(`📊 ${successCount}/${slideFiles.length} 页 | ${sizeKB} KB`);
    if (errorSlides.length > 0) {
      console.log(`⚠️  ${errorSlides.length} 页失败（已跳过）`);
    }
    console.log("━".repeat(50));
  }).catch(err => {
    console.error(`❌ 写入文件失败: ${err.message}`);
    process.exit(1);
  });
}

// ─── 运行 ───
compile();
