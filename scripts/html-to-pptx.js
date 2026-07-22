#!/usr/bin/env node

/**
 * Convert rendered HTML slides to PPTX.
 *
 * Rendering strategy:
 * 1. Use Playwright to render the real HTML/CSS/images/icons.
 * 2. Recreate simple CSS surfaces as native PPT shapes.
 * 3. Keep HTML tables as native PPT tables and images as PPT picture objects.
 * 4. Screenshot only explicitly marked complex visual layers.
 * 5. Add editable PPT text boxes at the same positions with computed styles.
 *
 * Markup conventions:
 * - Slide containers: [data-slide], .slide, .ppt-slide, section
 * - Native shapes: [data-ppt-shape], .ppt-shape, or simple CSS boxes.
 * - Snapshot modules: [data-ppt-snapshot], [data-ppt-component],
 *   [data-ppt-module], .ppt-snapshot, .ppt-component, .ppt-module
 * - Optional background-only layers: [data-ppt-background],
 *   .ppt-background, .slide-bg, .background-layer
 * - Force editable text: [data-ppt-text]
 * - Exclude editable text: [data-ppt-no-edit]
 */

const fs = require("fs");
const path = require("path");
const { fileURLToPath, pathToFileURL } = require("url");
const pptxgen = require("pptxgenjs");
const { scanHtmlFile } = require("./pptx-authoring-rules");

// sharp 用于截图瘦身(可选依赖)：缺失时 optimizeScreenshot 原样返回路径，不影响生成。
let sharp = null;
try { sharp = require("sharp"); } catch (_) { sharp = null; }

const DEFAULT_SLIDE_W_IN = 40 / 3;
const DEFAULT_SLIDE_H_IN = 7.5;
let SLIDE_W_IN = DEFAULT_SLIDE_W_IN;
let SLIDE_H_IN = DEFAULT_SLIDE_H_IN;
const PPTX_EMU_PER_IN = 914400;
const USER_CWD = process.env.INIT_CWD || process.cwd();

const DEFAULT_SLIDE_SELECTOR = "[data-slide], .slide, .ppt-slide, section";
const DEFAULT_SNAPSHOT_SELECTOR = [
  "[data-ppt-snapshot]",
  "[data-ppt-component]",
  "[data-ppt-module]",
  ".ppt-snapshot",
  ".ppt-component",
  ".ppt-module",
].join(", ");
const DEFAULT_SHAPE_SELECTOR = [
  "[data-ppt-shape]",
  ".ppt-shape",
].join(", ");
const DEFAULT_BACKGROUND_SELECTOR = [
  "[data-ppt-background]",
  ".ppt-background",
  ".slide-bg",
  ".background-layer",
].join(", ");
const DEFAULT_TEXT_SELECTOR = [
  "[data-ppt-text]",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "p",
  "li",
  "td",
  "th",
  "button",
  "a",
  "label",
  "blockquote",
  "figcaption",
  "small",
  "span",
  "strong",
  "em",
].join(", ");

function usage() {
  console.log(`
Usage:
  node scripts/html-to-pptx.js --html <input.html|url> --out <output.pptx>
  node scripts/html-to-pptx.js --slides-dir <slides/> --out <output.pptx>

Options:
  --slide-selector <css>      Slide selector. Default: ${DEFAULT_SLIDE_SELECTOR}
  --slides-dir <dir>          Convert every .html file in a directory into one PPT slide each.
  --snapshot-selector <css>   Module/div screenshot selector.
  --shape-selector <css>      Native PPT shape selector.
  --background-selector <css> Optional background-only screenshot selector.
  --text-selector <css>       Editable text selector.
  --width <px>                Browser viewport width. Default: 1280
  --height <px>               Browser viewport height. Default: 720
  --wait-until <event>        Page load event: load, domcontentloaded, or networkidle. Default: domcontentloaded
  --image-decode-timeout <ms> Wait for <img> decode after load. Default: 3000
  --settle <ms>               Extra wait after assets settle. Default: 0
  --browser-channel <name>    Playwright channel, e.g. chrome or msedge.
  --template-pptx <path>      Match output slide size to an existing PPTX.
  --title <title>             PPTX document title.
  --font-scale <number>       Scale editable text font sizes. Default: 1
  --force-font-face <name>    Override all editable PPT text/table fonts.
  --text-width-buffer <ratio> Expand editable text boxes horizontally. Default: 0.35
  --text-x-nudge <px>         Shift editable text horizontally in source pixels. Default: 0
  --text-y-nudge <px>         Shift editable text vertically in source pixels. Default: 0
  --screenshot-scale <n>      Screenshot device scale factor. Default: 1
  --no-module-screenshots     Legacy full-slide visual layer. Requires --allow-full-slide-image.
  --allow-full-slide-image    Allow --no-module-screenshots to create one full-slide image.
  --allow-large-snapshots     Allow explicit snapshot modules that cover most of a slide.
  --no-native-safety          Disable native-object safety checks.
  --auto-snapshots            Also screenshot unmarked visual divs/SVG/canvas as a legacy fallback.
  --fast-images               Directly embed simple local/data <img> sources. Default.
  --no-fast-images            Screenshot every <img> element to preserve exact CSS rendering.
  --visual-tables             Keep HTML tables as visual screenshots.
  --no-text                   Do not add editable text overlays.
  --strict-authoring          Fail on HTML authoring patterns that do not convert cleanly.
  --keep-assets               Keep temporary screenshot assets beside the output.
  --debug-overlay             Write per-slide color-coded diagnostic PNGs beside the output.
  --no-validate               Skip post-export PPTX validation.
`);
}

function parseArgs() {
  const args = process.argv.slice(2);
  const opts = defaultOptions();

  for (let i = 0; i < args.length; i++) {
    const key = args[i];
    const next = args[i + 1];
    if (key === "--help" || key === "-h") {
      usage();
      process.exit(0);
    } else if (key === "--html" && next) {
      opts.html = next;
      i++;
    } else if ((key === "--slides-dir" || key === "--slides") && next) {
      opts.slidesDir = next;
      i++;
    } else if (key === "--out" && next) {
      opts.out = next;
      i++;
    } else if (key === "--slide-selector" && next) {
      opts.slideSelector = next;
      i++;
    } else if (key === "--snapshot-selector" && next) {
      opts.snapshotSelector = next;
      i++;
    } else if (key === "--shape-selector" && next) {
      opts.shapeSelector = next;
      i++;
    } else if (key === "--background-selector" && next) {
      opts.backgroundSelector = next;
      i++;
    } else if (key === "--text-selector" && next) {
      opts.textSelector = next;
      i++;
    } else if (key === "--width" && next) {
      opts.width = Number(next);
      i++;
    } else if (key === "--height" && next) {
      opts.height = Number(next);
      i++;
    } else if (key === "--wait-until" && next) {
      opts.waitUntil = next;
      i++;
    } else if (key === "--image-decode-timeout" && next) {
      opts.imageDecodeTimeoutMs = Number(next);
      i++;
    } else if (key === "--settle" && next) {
      opts.settleMs = Number(next);
      i++;
    } else if (key === "--browser-channel" && next) {
      opts.browserChannel = next;
      i++;
    } else if (key === "--template-pptx" && next) {
      opts.templatePptx = next;
      i++;
    } else if (key === "--title" && next) {
      opts.title = next;
      i++;
    } else if (key === "--font-scale" && next) {
      opts.fontScale = Number(next);
      i++;
    } else if (key === "--force-font-face" && next) {
      opts.forceFontFace = next;
      i++;
    } else if (key === "--text-width-buffer" && next) {
      opts.textWidthBuffer = Number(next);
      i++;
    } else if (key === "--text-x-nudge" && next) {
      opts.textXNudge = Number(next);
      i++;
    } else if (key === "--text-y-nudge" && next) {
      opts.textYNudge = Number(next);
      i++;
    } else if (key === "--screenshot-scale" && next) {
      opts.screenshotScale = Number(next);
      i++;
    } else if (key === "--no-module-screenshots") {
      opts.moduleScreenshots = false;
    } else if (key === "--allow-full-slide-image") {
      opts.allowFullSlideImage = true;
    } else if (key === "--allow-large-snapshots") {
      opts.allowLargeSnapshots = true;
    } else if (key === "--no-native-safety") {
      opts.nativeSafety = false;
    } else if (key === "--auto-snapshots") {
      opts.autoSnapshots = true;
    } else if (key === "--fast-images") {
      opts.fastImages = true;
    } else if (key === "--no-fast-images") {
      opts.fastImages = false;
    } else if (key === "--native-tables") {
      opts.nativeTables = true;
    } else if (key === "--visual-tables") {
      opts.nativeTables = false;
    } else if (key === "--no-text") {
      opts.editableText = false;
    } else if (key === "--strict-authoring") {
      opts.strictAuthoring = true;
    } else if (key === "--keep-assets") {
      opts.keepAssets = true;
    } else if (key === "--debug-overlay") {
      opts.debugOverlay = true;
    } else if (key === "--no-validate") {
      opts.validate = false;
    } else {
      throw new Error(`Unknown argument: ${key}`);
    }
  }

  return validateOptions(opts, true);
}

function defaultOptions() {
  return {
    html: "",
    slidesDir: "",
    out: "./output/html-export.pptx",
    slideSelector: DEFAULT_SLIDE_SELECTOR,
    snapshotSelector: DEFAULT_SNAPSHOT_SELECTOR,
    shapeSelector: DEFAULT_SHAPE_SELECTOR,
    backgroundSelector: DEFAULT_BACKGROUND_SELECTOR,
    textSelector: DEFAULT_TEXT_SELECTOR,
    width: 1280,
    height: 720,
    waitUntil: "domcontentloaded",
    imageDecodeTimeoutMs: 3000,
    settleMs: 0,
    browserChannel: "",
    templatePptx: "",
    title: "",
    fontScale: 1,
    forceFontFace: "",
    textWidthBuffer: 0.35,
    textXNudge: 0,
    textYNudge: 0,
    screenshotScale: 1,
    moduleScreenshots: true,
    allowFullSlideImage: false,
    allowLargeSnapshots: false,
    nativeSafety: true,
    autoSnapshots: false,
    fastImages: true,
    nativeTables: true,
    editableText: true,
    strictAuthoring: false,
    keepAssets: false,
    debugOverlay: false,
    validate: true,
  };
}

function validateOptions(opts, printUsage = false) {
  opts.slidesDir = String(opts.slidesDir || "").trim();
  if (!opts.html && !opts.slidesDir) {
    if (printUsage) usage();
    throw new Error("Missing required --html or --slides-dir argument.");
  }
  if (opts.html && opts.slidesDir) {
    throw new Error("Use either --html or --slides-dir, not both.");
  }
  if (!Number.isFinite(opts.width) || opts.width <= 0) opts.width = 1280;
  if (!Number.isFinite(opts.height) || opts.height <= 0) opts.height = 720;
  opts.waitUntil = String(opts.waitUntil || "domcontentloaded").trim().toLowerCase();
  if (!["load", "domcontentloaded", "networkidle"].includes(opts.waitUntil)) opts.waitUntil = "load";
  if (!Number.isFinite(opts.imageDecodeTimeoutMs) || opts.imageDecodeTimeoutMs < 0) opts.imageDecodeTimeoutMs = 3000;
  if (!Number.isFinite(opts.settleMs) || opts.settleMs < 0) opts.settleMs = 0;
  if (!Number.isFinite(opts.fontScale) || opts.fontScale <= 0) opts.fontScale = 1;
  opts.forceFontFace = String(opts.forceFontFace || "").trim();
  if (!Number.isFinite(opts.textWidthBuffer) || opts.textWidthBuffer < 0) opts.textWidthBuffer = 0.35;
  if (!Number.isFinite(opts.textXNudge)) opts.textXNudge = 0;
  if (!Number.isFinite(opts.textYNudge)) opts.textYNudge = 0;
  if (!Number.isFinite(opts.screenshotScale) || opts.screenshotScale <= 0) opts.screenshotScale = 1;
  opts.screenshotScale = clamp(opts.screenshotScale, 1, 2);
  if (opts.moduleScreenshots === false && !opts.allowFullSlideImage) {
    throw new Error("--no-module-screenshots would create one full-slide image. Add --allow-full-slide-image only when this raster layer is intentional.");
  }

  return opts;
}

function normalizeConvertOptions(providedOpts) {
  if (!providedOpts) return parseArgs();
  return validateOptions({ ...defaultOptions(), ...providedOpts }, false);
}

function requirePlaywright() {
  try {
    return require("playwright");
  } catch (err) {
    throw new Error(
      "Playwright is required for HTML rendering. Run `npm --prefix scripts install`, " +
      "then `npx --prefix scripts playwright install chromium`."
    );
  }
}

function resolveUserPath(input) {
  return path.isAbsolute(input) ? input : path.resolve(USER_CWD, input);
}

function inputToUrl(input) {
  if (/^https?:\/\//i.test(input) || /^file:\/\//i.test(input)) return input;
  const resolved = resolveUserPath(input);
  if (!fs.existsSync(resolved)) {
    throw new Error(`HTML input not found: ${resolved}`);
  }
  return pathToFileURL(resolved).href;
}

function localHtmlPath(input) {
  if (!input) return "";
  if (/^https?:\/\//i.test(input)) return "";
  if (/^file:\/\//i.test(input)) {
    try {
      const filePath = fileURLToPath(input);
      return fs.existsSync(filePath) ? filePath : "";
    } catch (_) {
      return "";
    }
  }
  const resolved = resolveUserPath(input);
  return fs.existsSync(resolved) ? resolved : "";
}

function htmlInputsForOptions(opts) {
  if (!opts.slidesDir) {
    return [{ label: opts.html, url: inputToUrl(opts.html), filePath: localHtmlPath(opts.html) }];
  }
  const slidesDir = resolveUserPath(opts.slidesDir);
  if (!fs.existsSync(slidesDir) || !fs.statSync(slidesDir).isDirectory()) {
    throw new Error(`Slides directory not found: ${slidesDir}`);
  }
  const files = fs.readdirSync(slidesDir)
    .filter(name => /\.html?$/i.test(name))
    .sort((a, b) => a.localeCompare(b, "zh-CN", { numeric: true, sensitivity: "base" }));
  if (files.length === 0) {
    throw new Error(`Slides directory has no .html files: ${slidesDir}`);
  }
  return files.map(name => {
    const filePath = path.join(slidesDir, name);
    return { label: name, url: pathToFileURL(filePath).href, filePath };
  });
}

function runStaticAuthoringChecks(inputs) {
  const results = inputs
    .filter(input => input.filePath)
    .map(input => scanHtmlFile(input.filePath));
  const errors = [];
  results.forEach(result => {
    result.errors.forEach(message => errors.push(`${result.file}: ${message}`));
    result.warnings.forEach(message => errors.push(`${result.file}: ${message}`));
  });
  if (errors.length > 0) {
    throw new Error(
      "Strict static authoring validation failed:\n" +
      errors.map(message => `- ${message}`).join("\n")
    );
  }
}

function imageInputFromSource(src) {
  const value = String(src || "").trim();
  if (/^data:image\/(?:png|jpe?g|gif|webp);base64,/i.test(value)) return { data: value };
  if (/^file:\/\//i.test(value)) {
    try {
      const filePath = fileURLToPath(value);
      if (fs.existsSync(filePath)) return { path: filePath };
    } catch (_) {
      return null;
    }
  }
  if (path.isAbsolute(value) && fs.existsSync(value)) return { path: value };
  return null;
}

async function waitForPageAssets(page, timeoutMs) {
  if (!Number.isFinite(timeoutMs) || timeoutMs <= 0) return true;
  const timeout = new Promise(resolve => setTimeout(() => resolve(false), timeoutMs));
  const ready = page.evaluate(async () => {
    const images = Array.from(document.images || []);
    await Promise.all(images.map(img => {
      if (img.complete && img.naturalWidth > 0) return true;
      if (typeof img.decode === "function") return img.decode().catch(() => true);
      return new Promise(resolve => {
        img.addEventListener("load", () => resolve(true), { once: true });
        img.addEventListener("error", () => resolve(true), { once: true });
      });
    }));
    return true;
  });
  return Promise.race([ready, timeout]);
}

async function applyTemplateSlideSize(templatePath) {
  SLIDE_W_IN = DEFAULT_SLIDE_W_IN;
  SLIDE_H_IN = DEFAULT_SLIDE_H_IN;
  if (!templatePath) return;
  const resolved = resolveUserPath(templatePath);
  if (!fs.existsSync(resolved)) {
    throw new Error(`Template PPTX not found: ${resolved}`);
  }

  const JSZip = require("jszip");
  const zip = await JSZip.loadAsync(fs.readFileSync(resolved));
  const presentationName = Object.keys(zip.files)
    .find(fileName => fileName.replace(/\\/g, "/").toLowerCase() === "ppt/presentation.xml");
  const presentation = presentationName ? zip.file(presentationName) : null;
  if (!presentation) throw new Error(`Template PPTX is missing ppt/presentation.xml: ${resolved}`);

  const xml = await presentation.async("string");
  const sizeMatch = xml.match(/<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"[^>]*>/);
  if (!sizeMatch) throw new Error(`Template PPTX is missing slide size: ${resolved}`);

  SLIDE_W_IN = Number(sizeMatch[1]) / PPTX_EMU_PER_IN;
  SLIDE_H_IN = Number(sizeMatch[2]) / PPTX_EMU_PER_IN;
}

function ensureDir(filePath) {
  fs.mkdirSync(path.dirname(path.resolve(filePath)), { recursive: true });
}

function ensureStandardWideLayout(pres) {
  pres.defineLayout({
    name: "PPTX_DESIGN_WIDE",
    width: SLIDE_W_IN,
    height: SLIDE_H_IN,
  });
  pres.layout = "PPTX_DESIGN_WIDE";
}

function tempDirFor(outputPath) {
  const outDir = path.dirname(path.resolve(outputPath));
  const base = path.basename(outputPath, path.extname(outputPath));
  const dir = path.join(outDir, `.${base}-assets`);
  fs.rmSync(dir, { recursive: true, force: true });
  fs.mkdirSync(dir, { recursive: true });
  return dir;
}

function normalizeColor(cssColor) {
  if (!cssColor || cssColor === "transparent") return "000000";
  const rgba = cssColor.match(/rgba?\(([^)]+)\)/i);
  if (!rgba) return cssColor.replace(/^#/, "").slice(0, 6) || "000000";

  const parts = rgba[1].split(",").map(part => part.trim());
  const nums = parts.slice(0, 3).map(Number);
  if (nums.some(n => !Number.isFinite(n))) return "000000";
  return nums
    .map(n => Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, "0"))
    .join("");
}

function firstFontFamily(fontFamily) {
  if (!fontFamily) return "Arial";
  return fontFamily.split(",")[0].replace(/^['"]|['"]$/g, "").trim() || "Arial";
}

function mapAlign(textAlign) {
  if (textAlign === "center") return "center";
  if (textAlign === "right" || textAlign === "end") return "right";
  if (textAlign === "justify") return "justify";
  return "left";
}

function mapTextAlign(style) {
  if (style.justifyContent === "center" && (!style.textAlign || style.textAlign === "start" || style.textAlign === "left")) {
    return "center";
  }
  if ((style.justifyContent === "flex-end" || style.justifyContent === "end") &&
      (!style.textAlign || style.textAlign === "start" || style.textAlign === "left")) {
    return "right";
  }
  return mapAlign(style.textAlign);
}

function mapValign(verticalAlign) {
  if (verticalAlign === "middle") return "middle";
  if (verticalAlign === "bottom") return "bottom";
  return "top";
}

function mapTextValign(style) {
  if (style.alignItems === "center" || style.verticalAlign === "middle") return "middle";
  if (style.alignItems === "flex-end" || style.alignItems === "end" || style.verticalAlign === "bottom") return "bottom";
  return "top";
}

function clamp(value, min, max) {
  return Math.max(min, Math.min(max, value));
}

function clampSize(value, max) {
  if (max <= 0) return 0;
  return clamp(value, 0.01, max);
}

function round1(value) {
  return Math.round(value * 10) / 10;
}

function round3(value) {
  return Math.round(value * 1000) / 1000;
}

// Non-whitespace character count, matching the browser-side countChars metric
// so the editable/denominator ratio stays consistent end to end.
function nonSpaceChars(text) {
  return String(text || "").replace(/\s+/g, "").length;
}

function slideScale(slideRect) {
  return {
    x: SLIDE_W_IN / slideRect.width,
    y: SLIDE_H_IN / slideRect.height,
  };
}

function pxToPt(px, slideRect) {
  const scale = slideScale(slideRect);
  const inches = px * ((scale.x + scale.y) / 2);
  return inches * 72;
}

function cssPxToPtAt96Dpi(px) {
  return px * 0.75;
}

function textFontSizePt(style, slideRect, fontScale = 1) {
  return pxToPt(style.fontSize, slideRect) * fontScale;
}

function lineHeightToMultiple(lineHeight, fontSizePx) {
  const numeric = parseFloat(lineHeight);
  const fontSize = parseFloat(fontSizePx);
  if (!Number.isFinite(numeric) || !Number.isFinite(fontSize) || fontSize <= 0) return 1;
  if (String(lineHeight).trim().endsWith("%")) return clamp(numeric / 100, 0.8, 2.5);
  return clamp(numeric / fontSize, 0.8, 2.5);
}

function toPptRect(rect, slideRect) {
  const { x: sx, y: sy } = slideScale(slideRect);
  const x = clamp((rect.left - slideRect.left) * sx, 0, SLIDE_W_IN);
  const y = clamp((rect.top - slideRect.top) * sy, 0, SLIDE_H_IN);
  const w = rect.width * sx;
  const h = rect.height * sy;
  return {
    x,
    y,
    w: clampSize(w, SLIDE_W_IN - x),
    h: clampSize(h, SLIDE_H_IN - y),
  };
}

function pptRectIsUsable(rect) {
  return rect && rect.w > 0.01 && rect.h > 0.01;
}

async function launchBrowser(chromium, preferredChannel) {
  const candidates = preferredChannel
    ? [preferredChannel]
    : [undefined, "msedge", "chrome"];
  const errors = [];

  for (const channel of candidates) {
    try {
      return await chromium.launch({
        headless: true,
        channel,
      });
    } catch (err) {
      errors.push(`${channel || "bundled chromium"}: ${err.message.split("\n")[0]}`);
    }
  }

  throw new Error(`Unable to launch a Chromium browser. Tried ${errors.join("; ")}`);
}

async function markSlides(page, slideSelector, startIndex = 0) {
  const count = await page.evaluate(({ selector, startIndex }) => {
    function visible(el) {
      const style = window.getComputedStyle(el);
      const rect = el.getBoundingClientRect();
      return style.display !== "none" &&
        style.visibility !== "hidden" &&
        Number(style.opacity) !== 0 &&
        rect.width > 0 &&
        rect.height > 0;
    }

    let slides = Array.from(document.querySelectorAll(selector)).filter(visible);
    if (slides.length === 0) slides = [document.body];

    slides.forEach((slide, index) => {
      slide.setAttribute("data-pptx-slide-index", String(startIndex + index));
    });

    return slides.length;
  }, { selector: slideSelector, startIndex });

  return count;
}

async function analyzeSlide(page, index, opts) {
  return page.evaluate(({ index, snapshotSelector, shapeSelector, backgroundSelector, textSelector, moduleScreenshots, autoSnapshots, editableText, nativeTables, strictAuthoring, fastImages, allowLargeSnapshots }) => {
    let orderedElements = [];

    function visible(el) {
      const style = window.getComputedStyle(el);
      const rect = el.getBoundingClientRect();
      return style.display !== "none" &&
        style.visibility !== "hidden" &&
        Number(style.opacity) !== 0 &&
        rect.width > 0 &&
        rect.height > 0;
    }

    function rectFor(el) {
      const rect = el.getBoundingClientRect();
      return {
        left: rect.left,
        top: rect.top,
        width: rect.width,
        height: rect.height,
        right: rect.right,
        bottom: rect.bottom,
      };
    }

    function clamp(value, min, max) {
      return Math.max(min, Math.min(max, value));
    }

    function hasText(el) {
      return Boolean((el.innerText || el.textContent || "").replace(/\s+/g, " ").trim());
    }

    function hasDirectText(el) {
      return Array.from(el.childNodes).some(node =>
        node.nodeType === Node.TEXT_NODE && node.textContent.replace(/\s+/g, "").length > 0
      );
    }

    function isInlineTextElement(el) {
      const display = window.getComputedStyle(el).display;
      return display === "contents" ||
        display.startsWith("inline") ||
        /^(SPAN|STRONG|EM|SMALL|B|I|U|S|MARK|SUB|SUP|A|LABEL)$/i.test(el.tagName);
    }

    function textValue(el) {
      return (el.innerText || el.textContent || "")
        .replace(/\u00a0/g, " ")
        .replace(/[ \t]+\n/g, "\n")
        .replace(/\n[ \t]+/g, "\n")
        .replace(/[ \t]{2,}/g, " ")
        .replace(/\n{3,}/g, "\n\n")
        .trim();
    }

    function normalizeRunText(text) {
      return (text || "")
        .replace(/\u00a0/g, " ")
        .replace(/[ \t\r\n]+/g, " ");
    }

    function normalizeBlockText(text) {
      return (text || "")
        .replace(/\u00a0/g, " ")
        .replace(/[ \t]+\n/g, "\n")
        .replace(/\n[ \t]+/g, "\n")
        .replace(/[ \t]{2,}/g, " ");
    }

    function numericStyleValue(value) {
      const numeric = parseFloat(value);
      return Number.isFinite(numeric) ? numeric : 0;
    }

    function contentRectFor(el) {
      const style = window.getComputedStyle(el);
      const rect = rectFor(el);
      const left = rect.left + numericStyleValue(style.paddingLeft);
      const top = rect.top + numericStyleValue(style.paddingTop);
      const right = rect.right - numericStyleValue(style.paddingRight);
      const bottom = rect.bottom - numericStyleValue(style.paddingBottom);
      if (right <= left || bottom <= top) return rect;
      return {
        left,
        top,
        width: right - left,
        height: bottom - top,
        right,
        bottom,
      };
    }

    function isLeafTextDiv(el) {
      if (!/^(DIV|SECTION|ARTICLE|ASIDE|HEADER|FOOTER)$/i.test(el.tagName)) return false;
      if (!hasText(el)) return false;
      const textChildren = Array.from(el.children).filter(child => visible(child) && hasText(child));
      if (textChildren.length === 0) return true;

      // Mixed inline copy such as:
      // <div class="insight-box">文字 <span>97%</span> 文字</div>
      // should become one editable PPT text box. Otherwise only the spans are
      // selected and the surrounding direct text disappears.
      return hasDirectText(el) && textChildren.every(isInlineTextElement);
    }

    function textExcluded(el) {
      if (el.closest("[data-ppt-no-edit], [data-ppt-no-text], [aria-hidden='true']")) return true;
      return nativeTables && Boolean(el.closest("table, [data-pptx-native-table]"));
    }

    function transparentBackground(value) {
      return !value || value === "transparent" || /rgba?\(0,\s*0,\s*0,\s*0\)/i.test(value);
    }

    function cssAlpha(value) {
      if (transparentBackground(value)) return 0;
      const rgba = String(value || "").match(/rgba?\(([^)]+)\)/i);
      if (!rgba) return 1;
      const parts = rgba[1].split(",").map(part => part.trim());
      if (parts.length < 4) return 1;
      const alpha = Number(parts[3]);
      return Number.isFinite(alpha) ? clamp(alpha, 0, 1) : 1;
    }

    function solidColor(value) {
      return !transparentBackground(value) ? value : "";
    }

    function applyTextTransform(text, transform) {
      const value = String(text || "");
      if (transform === "uppercase") return value.toUpperCase();
      if (transform === "lowercase") return value.toLowerCase();
      if (transform === "capitalize") {
        return value.replace(/(^|[\s-])([^\s-])/g, (_match, prefix, first) => `${prefix}${first.toUpperCase()}`);
      }
      return value;
    }

    // Short, human-readable source locator for the decision manifest.
    function descriptorFor(el) {
      const tag = el.tagName.toLowerCase();
      const id = el.id ? `#${el.id}` : "";
      const cls = el.classList && el.classList.length ? `.${el.classList[0]}` : "";
      const hints = [];
      if (el.hasAttribute("data-ppt-component")) hints.push("[data-ppt-component]");
      else if (el.hasAttribute("data-ppt-snapshot")) hints.push("[data-ppt-snapshot]");
      else if (el.hasAttribute("data-ppt-module")) hints.push("[data-ppt-module]");
      else if (el.hasAttribute("data-ppt-text")) hints.push("[data-ppt-text]");
      else if (el.hasAttribute("data-ppt-background")) hints.push("[data-ppt-background]");
      else if (el.hasAttribute("data-ppt-no-edit")) hints.push("[data-ppt-no-edit]");
      else if (el.hasAttribute("data-ppt-no-text")) hints.push("[data-ppt-no-text]");
      let descriptor = `${tag}${id}${cls}${hints.join("")}`;
      if (descriptor.length > 48) descriptor = `${descriptor.slice(0, 47)}…`;
      return descriptor;
    }

    // Count non-whitespace visible text characters. withinExcluded=true counts
    // only text inside [data-ppt-no-edit]/[data-ppt-no-text] regions; false counts
    // all other visible text. aria-hidden and non-rendered text are always skipped.
    function countChars(rootEl, withinExcluded) {
      let total = 0;
      const walker = document.createTreeWalker(rootEl, NodeFilter.SHOW_TEXT, null);
      let node = walker.nextNode();
      while (node) {
        const parent = node.parentElement;
        if (parent &&
            !/^(SCRIPT|STYLE|NOSCRIPT|TITLE|TEXTAREA|INPUT|SELECT)$/i.test(parent.tagName) &&
            !parent.closest("[aria-hidden='true']")) {
          const isExcluded = Boolean(parent.closest("[data-ppt-no-edit], [data-ppt-no-text]"));
          if (withinExcluded === isExcluded) {
            const text = (node.textContent || "").replace(/\s+/g, "");
            if (text && visible(parent)) total += text.length;
          }
        }
        node = walker.nextNode();
      }
      return total;
    }

    function rotationFromTransform(transform) {
      if (!transform || transform === "none") return 0;
      const rotate = transform.match(/rotate\((-?\d+(?:\.\d+)?)deg\)/i);
      if (rotate) return parseFloat(rotate[1]) || 0;

      const matrix = transform.match(/^matrix\(([^)]+)\)$/i);
      if (matrix) {
        const parts = matrix[1].split(",").map(part => parseFloat(part.trim()));
        if (parts.length >= 4 && parts.every(Number.isFinite)) {
          return Math.atan2(parts[1], parts[0]) * (180 / Math.PI);
        }
      }

      const matrix3d = transform.match(/^matrix3d\(([^)]+)\)$/i);
      if (matrix3d) {
        const parts = matrix3d[1].split(",").map(part => parseFloat(part.trim()));
        if (parts.length >= 16 && parts.every(Number.isFinite)) {
          return Math.atan2(parts[1], parts[0]) * (180 / Math.PI);
        }
      }

      return 0;
    }

    function writingModeRotation(writingMode) {
      if (writingMode === "vertical-rl") return 90;
      if (writingMode === "vertical-lr") return 270;
      return 0;
    }

    function normalizeRotation(value) {
      if (!Number.isFinite(value)) return 0;
      let normalized = value % 360;
      if (normalized > 180) normalized -= 360;
      if (normalized <= -180) normalized += 360;
      return Math.abs(normalized) < 0.01 ? 0 : normalized;
    }

    function hasVisiblePseudo(el, pseudo) {
      const style = window.getComputedStyle(el, pseudo);
      const content = style.content;
      if (!content || content === "none" || content === "normal") return false;
      const rect = rectFor(el);
      const width = numericStyleValue(style.width);
      const height = numericStyleValue(style.height);
      return rect.width > 0 && rect.height > 0 && (width > 0 || height > 0 || !transparentBackground(style.backgroundColor));
    }

    function hasVisualBox(el) {
      const style = window.getComputedStyle(el);
      const rect = rectFor(el);
      if (rect.width < 2 || rect.height < 2) return false;
      if (!transparentBackground(style.backgroundColor)) return true;
      if (style.backgroundImage && style.backgroundImage !== "none") return true;
      if (style.borderImageSource && style.borderImageSource !== "none") return true;
      if (style.boxShadow && style.boxShadow !== "none") return true;
      if (parseFloat(style.borderTopWidth) > 0 ||
          parseFloat(style.borderRightWidth) > 0 ||
          parseFloat(style.borderBottomWidth) > 0 ||
          parseFloat(style.borderLeftWidth) > 0) return true;
      if (parseFloat(style.borderTopLeftRadius) > 0 ||
          parseFloat(style.borderTopRightRadius) > 0 ||
          parseFloat(style.borderBottomRightRadius) > 0 ||
          parseFloat(style.borderBottomLeftRadius) > 0) return true;
      if (hasVisiblePseudo(el, "::before") || hasVisiblePseudo(el, "::after")) return true;
      return /^(IMG|SVG|CANVAS|VIDEO)$/i.test(el.tagName) || el.getAttribute("role") === "img";
    }

    function hasOwnVisualSurface(el) {
      const style = window.getComputedStyle(el);
      return !transparentBackground(style.backgroundColor) ||
        (style.backgroundImage && style.backgroundImage !== "none") ||
        (style.boxShadow && style.boxShadow !== "none") ||
        parseFloat(style.borderTopWidth) > 0 ||
        parseFloat(style.borderRightWidth) > 0 ||
        parseFloat(style.borderBottomWidth) > 0 ||
        parseFloat(style.borderLeftWidth) > 0 ||
        hasVisiblePseudo(el, "::before") ||
        hasVisiblePseudo(el, "::after");
    }

    function matchesSelector(el, selector) {
      if (!selector) return false;
      try {
        return el.matches(selector);
      } catch (_) {
        return false;
      }
    }

    function domOrder(el) {
      const indexOfEl = orderedElements.indexOf(el);
      return indexOfEl >= 0 ? indexOfEl : 0;
    }

    function layerInfo(el) {
      const explicitAttrs = ["data-ppt-layer", "data-ppt-z", "data-ppt-z-index"];
      let current = el;
      while (current && current !== slide.parentElement) {
        for (const name of explicitAttrs) {
          if (!current.hasAttribute(name)) continue;
          const value = Number(current.getAttribute(name));
          if (Number.isFinite(value)) {
            return {
              zOrder: value,
              zSource: current === el ? name : `ancestor-${name}`,
            };
          }
        }
        if (current === slide) break;
        current = current.parentElement;
      }
      const style = window.getComputedStyle(el);
      const zIndex = Number(style.zIndex);
      if (Number.isFinite(zIndex)) return { zOrder: zIndex, zSource: "css-z-index" };
      return { zOrder: 0, zSource: "" };
    }

    function visibleBorderSides(style) {
      return ["Top", "Right", "Bottom", "Left"].filter(side => {
        const width = parseFloat(style[`border${side}Width`]);
        const borderStyle = style[`border${side}Style`];
        const color = style[`border${side}Color`];
        return Number.isFinite(width) && width > 0 &&
          borderStyle !== "none" &&
          borderStyle !== "hidden" &&
          !transparentBackground(color);
      });
    }

    function firstVisibleBorderColor(style, sides) {
      const side = sides[0];
      return side ? style[`border${side}Color`] : "";
    }

    function firstVisibleBorderStyle(style, sides) {
      const side = sides[0];
      return side ? style[`border${side}Style`] : "";
    }

    function maxBorderWidth(style, sides) {
      return sides.reduce((max, side) => Math.max(max, parseFloat(style[`border${side}Width`]) || 0), 0);
    }

    function maxRadius(style) {
      return Math.max(
        parseFloat(style.borderTopLeftRadius) || 0,
        parseFloat(style.borderTopRightRadius) || 0,
        parseFloat(style.borderBottomRightRadius) || 0,
        parseFloat(style.borderBottomLeftRadius) || 0
      );
    }

    function parseCssShadow(value) {
      if (!value || value === "none") return null;
      const shadows = String(value)
        .split(/,(?![^()]*\))/)
        .map(part => part.trim())
        .filter(Boolean);
      const raw = shadows.find(part => !/\binset\b/i.test(part));
      if (!raw) return null;

      const colorMatch = raw.match(/rgba?\([^)]+\)|#[0-9a-fA-F]{3,8}/);
      const color = colorMatch ? colorMatch[0] : "rgba(0, 0, 0, 0.25)";
      const numericPart = colorMatch ? raw.replace(colorMatch[0], " ") : raw;
      const nums = (numericPart.match(/-?\d*\.?\d+px/g) || []).map(item => parseFloat(item));
      if (nums.length < 2) return null;

      return {
        color: solidColor(color) || "rgb(0, 0, 0)",
        alpha: cssAlpha(color),
        offsetX: nums[0] || 0,
        offsetY: nums[1] || 0,
        blur: nums[2] || 0,
      };
    }

    function isNativeShapeCandidate(el, options = {}) {
      const allowSnapshotMarked = Boolean(options.allowSnapshotMarked);
      if (!/^(DIV|SECTION|ARTICLE|ASIDE|HEADER|FOOTER|FIGURE|SPAN|HR)$/i.test(el.tagName)) return false;
      if (el === slide || el.closest("[data-ppt-no-shape], [data-ppt-no-image], [aria-hidden='true']")) return false;
      if (nativeTables && el.closest("table")) return false;
      if (!allowSnapshotMarked &&
          !el.hasAttribute("data-pptx-bypassed-snapshot") &&
          (matchesSelector(el, backgroundSelector) || matchesSelector(el, snapshotSelector))) return false;

      const style = window.getComputedStyle(el);
      const rect = rectFor(el);
      if (rect.width < 2 || rect.height < 2) return false;
      if (style.backgroundImage && style.backgroundImage !== "none") return false;
      if ((style.clipPath && style.clipPath !== "none") || (style.maskImage && style.maskImage !== "none")) return false;
      if (hasVisiblePseudo(el, "::before") || hasVisiblePseudo(el, "::after")) return false;

      const explicit = matchesSelector(el, shapeSelector);
      const hasBg = !transparentBackground(style.backgroundColor);
      const borderSides = visibleBorderSides(style);
      return explicit || hasBg || borderSides.length > 0 || maxRadius(style) > 0;
    }

    function nativeShapeInfo(el, shapeIndex) {
      const style = window.getComputedStyle(el);
      const rect = rectFor(el);
      const borderSides = visibleBorderSides(style);
      const borderColor = firstVisibleBorderColor(style, borderSides);
      const borderStyle = firstVisibleBorderStyle(style, borderSides);
      const borderWidth = maxBorderWidth(style, borderSides);
      const radiusPx = maxRadius(style);
      const minSide = Math.max(1, Math.min(rect.width, rect.height));
      const isHorizontalLine = rect.height <= 4 && rect.width >= 8 && rect.width / Math.max(1, rect.height) >= 4;
      const isVerticalLine = rect.width <= 4 && rect.height >= 8 && rect.height / Math.max(1, rect.width) >= 4;
      const opacity = Number.isFinite(parseFloat(style.opacity)) ? parseFloat(style.opacity) : 1;
      let shapeType = "rect";
      if (isHorizontalLine || isVerticalLine) shapeType = "line";
      else if (radiusPx >= minSide * 0.45) shapeType = "oval";
      else if (radiusPx > 0) shapeType = "roundRect";

      return {
        index: shapeIndex,
        source: descriptorFor(el),
        locator: `data-pptx-shape-index="${index}-${shapeIndex}"`,
        rect,
        order: domOrder(el),
        ...layerInfo(el),
        shapeType,
        reason: el.hasAttribute("data-pptx-bypassed-snapshot") ? "snapshot marker bypassed for native shape"
          : matchesSelector(el, shapeSelector) ? "shape selector" : "auto native shape",
        style: {
          backgroundColor: solidColor(style.backgroundColor),
          fillAlpha: cssAlpha(style.backgroundColor) * opacity,
          borderColor: solidColor(borderColor),
          borderStyle,
          borderWidth,
          borderAlpha: cssAlpha(borderColor) * opacity,
          radiusPx,
          shadow: parseCssShadow(style.boxShadow),
          rotate: normalizeRotation(writingModeRotation(style.writingMode || "") || rotationFromTransform(style.transform || "")),
          dashType: el.getAttribute("data-ppt-line-dash") || "",
          beginArrowType: el.getAttribute("data-ppt-line-start") ||
            el.getAttribute("data-ppt-begin-arrow") ||
            el.getAttribute("data-ppt-arrow-start") ||
            "",
          endArrowType: el.getAttribute("data-ppt-line-end") ||
            el.getAttribute("data-ppt-end-arrow") ||
            el.getAttribute("data-ppt-arrow-end") ||
            "",
        },
      };
    }

    function nativeImageInfo(el, imageIndex) {
      const style = window.getComputedStyle(el);
      const src = el.currentSrc || el.src || el.getAttribute("src") || "";
      const objectFit = style.objectFit || "fill";
      const opacity = Number.isFinite(parseFloat(style.opacity)) ? parseFloat(style.opacity) : 1;
      const borderSides = visibleBorderSides(style);
      const hasRadius = maxRadius(style) > 0;
      const hasBorder = borderSides.length > 0 || (style.borderImageSource && style.borderImageSource !== "none");
      const hasFilter = (style.filter && style.filter !== "none") ||
        (style.backdropFilter && style.backdropFilter !== "none");
      const hasMaskOrClip = (style.clipPath && style.clipPath !== "none") ||
        (style.maskImage && style.maskImage !== "none");
      const simpleSource = /^data:image\/(?:png|jpe?g|gif|webp);base64,/i.test(src) ||
        (/^file:\/\//i.test(src) && !/\.svg(?:[?#].*)?$/i.test(src));
      function imageSizingModeForObjectFit(value) {
        const mode = String(value || "fill").trim().toLowerCase();
        if (mode === "cover") return "cover";
        if (mode === "contain" || mode === "scale-down") return "contain";
        return "";
      }

      const sizingMode = imageSizingModeForObjectFit(objectFit);
      const direct = Boolean(fastImages && simpleSource && opacity >= 0.999 &&
        !hasRadius && !hasBorder && !hasFilter && !hasMaskOrClip &&
        (!objectFit || objectFit === "fill" || sizingMode));
      return {
        index: imageIndex,
        source: descriptorFor(el),
        locator: `data-pptx-image-index="${index}-${imageIndex}"`,
        rect: rectFor(el),
        order: domOrder(el),
        ...layerInfo(el),
        alt: el.getAttribute("alt") || "",
        src,
        direct,
        sizingMode,
        naturalWidth: el.naturalWidth || 0,
        naturalHeight: el.naturalHeight || 0,
        reason: direct
          ? (sizingMode ? `<img> direct source with ${sizingMode} sizing` : "<img> direct source")
          : "<img> css screenshot",
        style: {
          shadow: parseCssShadow(style.boxShadow),
          rotate: normalizeRotation(writingModeRotation(style.writingMode || "") || rotationFromTransform(style.transform || "")),
        },
      };
    }

    function paintForSvg(el) {
      const style = window.getComputedStyle(el);
      const stroke = style.stroke && style.stroke !== "none" ? style.stroke : "";
      const fill = style.fill && style.fill !== "none" ? style.fill : "";
      const opacity = Number.isFinite(parseFloat(style.opacity)) ? parseFloat(style.opacity) : 1;
      const strokeOpacity = Number.isFinite(parseFloat(style.strokeOpacity)) ? parseFloat(style.strokeOpacity) : 1;
      const fillOpacity = Number.isFinite(parseFloat(style.fillOpacity)) ? parseFloat(style.fillOpacity) : 1;
      const ownerSvg = el.closest("svg");
      const attr = name => el.getAttribute(name) || (ownerSvg ? ownerSvg.getAttribute(name) : "") || "";
      return {
        strokeColor: solidColor(stroke),
        strokeAlpha: cssAlpha(stroke || "rgb(0,0,0)") * strokeOpacity * opacity,
        strokeWidth: numericStyleValue(style.strokeWidth) || 1.5,
        strokeDasharray: style.strokeDasharray || "",
        strokeLinecap: style.strokeLinecap || "round",
        fillColor: solidColor(fill),
        fillAlpha: cssAlpha(fill || "rgb(0,0,0)") * fillOpacity * opacity,
        dashType: attr("data-ppt-line-dash"),
        beginArrowType: attr("data-ppt-line-start") || attr("data-ppt-begin-arrow") || attr("data-ppt-arrow-start"),
        endArrowType: attr("data-ppt-line-end") || attr("data-ppt-end-arrow") || attr("data-ppt-arrow-end"),
      };
    }

    function svgPoint(svg, el, x, y) {
      const point = svg.createSVGPoint();
      point.x = Number(x) || 0;
      point.y = Number(y) || 0;
      const matrix = el.getScreenCTM && el.getScreenCTM();
      if (!matrix) return null;
      const out = point.matrixTransform(matrix);
      return { x: out.x, y: out.y };
    }

    function svgRectPrimitive(svg, el) {
      const paint = paintForSvg(el);
      const x = numericStyleValue(el.getAttribute("x"));
      const y = numericStyleValue(el.getAttribute("y"));
      const w = numericStyleValue(el.getAttribute("width"));
      const h = numericStyleValue(el.getAttribute("height"));
      if (w <= 0 || h <= 0) return null;
      const p1 = svgPoint(svg, el, x, y);
      const p2 = svgPoint(svg, el, x + w, y + h);
      if (!p1 || !p2) return null;
      const rx = Math.max(
        numericStyleValue(el.getAttribute("rx")),
        numericStyleValue(el.getAttribute("ry"))
      );
      return {
        kind: rx > 0 ? "roundRect" : "rect",
        rect: {
          left: Math.min(p1.x, p2.x),
          top: Math.min(p1.y, p2.y),
          width: Math.abs(p2.x - p1.x),
          height: Math.abs(p2.y - p1.y),
          right: Math.max(p1.x, p2.x),
          bottom: Math.max(p1.y, p2.y),
        },
        paint,
        radiusPx: rx,
      };
    }

    function svgOvalPrimitive(svg, el) {
      const paint = paintForSvg(el);
      const isCircle = /^CIRCLE$/i.test(el.tagName);
      const cx = numericStyleValue(el.getAttribute("cx"));
      const cy = numericStyleValue(el.getAttribute("cy"));
      const rx = isCircle ? numericStyleValue(el.getAttribute("r")) : numericStyleValue(el.getAttribute("rx"));
      const ry = isCircle ? numericStyleValue(el.getAttribute("r")) : numericStyleValue(el.getAttribute("ry"));
      if (rx <= 0 || ry <= 0) return null;
      const p1 = svgPoint(svg, el, cx - rx, cy - ry);
      const p2 = svgPoint(svg, el, cx + rx, cy + ry);
      if (!p1 || !p2) return null;
      return {
        kind: "oval",
        rect: {
          left: Math.min(p1.x, p2.x),
          top: Math.min(p1.y, p2.y),
          width: Math.abs(p2.x - p1.x),
          height: Math.abs(p2.y - p1.y),
          right: Math.max(p1.x, p2.x),
          bottom: Math.max(p1.y, p2.y),
        },
        paint,
      };
    }

    function pointsFromList(svg, el) {
      const attr = el.getAttribute("points") || "";
      const nums = (attr.match(/-?\d*\.?\d+(?:e[-+]?\d+)?/gi) || []).map(Number);
      const points = [];
      for (let i = 0; i + 1 < nums.length; i += 2) {
        const point = svgPoint(svg, el, nums[i], nums[i + 1]);
        if (point) points.push(point);
      }
      return points;
    }

    function svgLinePrimitive(svg, el) {
      const p1 = svgPoint(svg, el, el.getAttribute("x1"), el.getAttribute("y1"));
      const p2 = svgPoint(svg, el, el.getAttribute("x2"), el.getAttribute("y2"));
      if (!p1 || !p2) return null;
      return { kind: "polyline", points: [p1, p2], paint: paintForSvg(el), closed: false };
    }

    function svgPolylinePrimitive(svg, el) {
      const points = pointsFromList(svg, el);
      if (points.length < 2) return null;
      return { kind: "polyline", points, paint: paintForSvg(el), closed: /^POLYGON$/i.test(el.tagName) };
    }

    function svgPathPrimitive(svg, el) {
      if (typeof el.getTotalLength !== "function" || typeof el.getPointAtLength !== "function") return null;
      const length = el.getTotalLength();
      if (!Number.isFinite(length) || length <= 0) return null;
      const samples = Math.max(2, Math.min(96, Math.ceil(length / 6)));
      const points = [];
      for (let i = 0; i <= samples; i++) {
        const local = el.getPointAtLength((length * i) / samples);
        const point = svgPoint(svg, el, local.x, local.y);
        if (point) points.push(point);
      }
      if (points.length < 2) return null;
      const d = el.getAttribute("d") || "";
      return { kind: "polyline", points, paint: paintForSvg(el), closed: /z\s*$/i.test(d.trim()) };
    }

    function svgIconPrimitives(svg) {
      const primitives = [];
      const unsupported = [];
      const els = Array.from(svg.querySelectorAll("line, polyline, polygon, rect, circle, ellipse, path"));
      els.forEach(el => {
        const tag = el.tagName.toUpperCase();
        let primitive = null;
        try {
          if (tag === "LINE") primitive = svgLinePrimitive(svg, el);
          else if (tag === "POLYLINE" || tag === "POLYGON") primitive = svgPolylinePrimitive(svg, el);
          else if (tag === "RECT") primitive = svgRectPrimitive(svg, el);
          else if (tag === "CIRCLE" || tag === "ELLIPSE") primitive = svgOvalPrimitive(svg, el);
          else if (tag === "PATH") primitive = svgPathPrimitive(svg, el);
        } catch (_) {
          primitive = null;
        }
        if (primitive) primitives.push(primitive);
        else unsupported.push(tag.toLowerCase());
      });
      if (els.length === 0) unsupported.push("empty-svg");
      return { primitives, unsupported };
    }

    function hasUnsupportedSvgEffects(svg) {
      return Boolean(svg.querySelector("filter, mask, clipPath, linearGradient, radialGradient, pattern, image, foreignObject"));
    }

    function nativeIconInfo(svg, iconIndex) {
      const parsed = svgIconPrimitives(svg);
      return {
        index: iconIndex,
        source: descriptorFor(svg),
        locator: `data-pptx-icon-index="${index}-${iconIndex}"`,
        rect: rectFor(svg),
        order: domOrder(svg),
        ...layerInfo(svg),
        reason: hasUnsupportedSvgEffects(svg) ? "svg fallback" : "svg primitives",
        primitives: parsed.primitives,
        unsupported: parsed.unsupported,
        fallback: hasUnsupportedSvgEffects(svg) || parsed.primitives.length === 0,
      };
    }

    function forceSnapshot(el) {
      return el.hasAttribute("data-ppt-force-snapshot") ||
        el.hasAttribute("data-ppt-allow-snapshot") ||
        el.hasAttribute("data-ppt-allow-large-snapshot");
    }

    function containsRasterRequiredDescendant(el) {
      if (el.querySelector("canvas, video, foreignObject")) return true;
      return Array.from(el.querySelectorAll("svg")).some(svg => hasUnsupportedSvgEffects(svg));
    }

    function shouldBypassSnapshotForNativeShape(el) {
      return !forceSnapshot(el) &&
        isNativeShapeCandidate(el, { allowSnapshotMarked: true }) &&
        !containsRasterRequiredDescendant(el);
    }

    function areaRatioFor(rect) {
      const slideArea = Math.max(1, slideRect.width * slideRect.height);
      return clamp((rect.width * rect.height) / slideArea, 0, 1);
    }

    function allowsLargeSnapshot(el) {
      return Boolean(allowLargeSnapshots || el.hasAttribute("data-ppt-allow-large-snapshot"));
    }

    function visualChildrenOf(el) {
      return Array.from(el.children).filter(child => visible(child) && hasVisualBox(child));
    }

    function isAutoSnapshotCandidate(el) {
      if (!/^(DIV|SECTION|ARTICLE|ASIDE|HEADER|FOOTER|FIGURE|IMG|SVG|CANVAS|VIDEO)$/i.test(el.tagName)) return false;
      if (el === slide || el.closest("[data-ppt-no-snapshot], [data-ppt-no-image], [aria-hidden='true']")) return false;
      if (nativeTables && el.closest("table")) return false;
      if (!hasVisualBox(el)) return false;

      const rect = rectFor(el);
      const slideArea = Math.max(1, slideRect.width * slideRect.height);
      const areaRatio = (rect.width * rect.height) / slideArea;
      const hasExplicitVisual = /^(IMG|SVG|CANVAS|VIDEO)$/i.test(el.tagName) ||
        Boolean(el.querySelector("img, svg, canvas, video, [role='img']"));
      const children = visualChildrenOf(el);

      if (areaRatio > 0.9 && children.length > 0) return false;
      if (children.length > 0 && !hasExplicitVisual && !hasOwnVisualSurface(el)) {
        return false;
      }
      return true;
    }

    function styleFor(el) {
      const style = window.getComputedStyle(el);
      const writingMode = style.writingMode || "";
      const transform = style.transform || "";
      const rotate = normalizeRotation(writingModeRotation(writingMode) || rotationFromTransform(transform));
      return {
        color: style.color,
        backgroundColor: transparentBackground(style.backgroundColor) ? "" : style.backgroundColor,
        fontSize: parseFloat(style.fontSize) || 12,
        fontFamily: style.fontFamily,
        fontWeight: style.fontWeight,
        fontStyle: style.fontStyle,
        letterSpacing: style.letterSpacing,
        textAlign: style.textAlign,
        verticalAlign: style.verticalAlign,
        display: style.display,
        justifyContent: style.justifyContent,
        alignItems: style.alignItems,
        lineHeight: style.lineHeight,
        textTransform: style.textTransform,
        textShadow: parseCssShadow(style.textShadow),
        writingMode,
        transform,
        rotate,
        opacity: parseFloat(style.opacity || "1"),
      };
    }

    function runOptionsFor(nodeEl) {
      const style = styleFor(nodeEl);
      return {
        color: style.color,
        fontSize: style.fontSize,
        fontFamily: style.fontFamily,
        fontWeight: style.fontWeight,
        fontStyle: style.fontStyle,
        letterSpacing: style.letterSpacing,
        opacity: style.opacity,
        textShadow: style.textShadow,
      };
    }

    function richTextRunsFor(el) {
      if (!hasDirectText(el)) return [];
      const runs = [];

      function pushRun(text, sourceEl) {
        const sourceStyle = styleFor(sourceEl || el);
        const normalized = applyTextTransform(normalizeRunText(text), sourceStyle.textTransform);
        if (!normalized) return;
        runs.push({
          text: normalized,
          style: runOptionsFor(sourceEl || el),
        });
      }

      function walk(node, sourceEl) {
        if (node.nodeType === Node.TEXT_NODE) {
          pushRun(node.textContent, sourceEl);
          return;
        }
        if (node.nodeType !== Node.ELEMENT_NODE) return;

        const childEl = node;
        if (!visible(childEl) || textExcluded(childEl)) return;
        if (!isInlineTextElement(childEl)) return;
        Array.from(childEl.childNodes).forEach(child => walk(child, childEl));
      }

      Array.from(el.childNodes).forEach(node => walk(node, el));
      while (runs.length > 0 && !runs[0].text.trim()) runs.shift();
      while (runs.length > 0 && !runs[runs.length - 1].text.trim()) runs.pop();
      if (runs.length === 0) return [];
      runs[0].text = runs[0].text.replace(/^\s+/, "");
      runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, "");
      return runs.filter(run => run.text);
    }

    function blockRichTextRunsFor(el) {
      const textBlocks = Array.from(el.querySelectorAll("h1, h2, h3, h4, h5, h6, p, li, blockquote, figcaption, small"))
        .filter(child => visible(child) && hasText(child) && !textExcluded(child));
      if (textBlocks.length === 0) return [];

      const runs = [];
      textBlocks.forEach((block, blockIndex) => {
        const blockRuns = richTextRunsFor(block);
        const blockStyle = styleFor(block);
        const sourceRuns = blockRuns.length > 0
          ? blockRuns
          : [{
            text: applyTextTransform(normalizeBlockText(textValue(block)), blockStyle.textTransform),
            style: runOptionsFor(block),
          }];
        sourceRuns.forEach(run => {
          if (!run.text) return;
          runs.push(run);
        });
        if (blockIndex < textBlocks.length - 1 && runs.length > 0) {
          runs[runs.length - 1] = {
            ...runs[runs.length - 1],
            text: `${runs[runs.length - 1].text}\n`,
          };
        }
      });
      return runs.filter(run => run.text);
    }

    function jsonFromChartElement(el) {
      const raw = el.getAttribute("data-ppt-chart-data") ||
        el.getAttribute("data-chart-data") ||
        "";
      if (raw) {
        try { return JSON.parse(raw); } catch (_) { return null; }
      }
      const script = el.querySelector("script[type='application/json'], script[type='application/pptx-chart+json']");
      if (!script) return null;
      try { return JSON.parse(script.textContent || ""); } catch (_) { return null; }
    }

    function normalizeChartKind(value) {
      const kind = String(value || "").trim().toLowerCase();
      if (kind === "column" || kind === "bar") return "bar";
      if (kind === "line") return "line";
      if (kind === "pie") return "pie";
      return "";
    }

    function chartPayloadFor(el) {
      const data = jsonFromChartElement(el);
      const kind = normalizeChartKind(
        el.getAttribute("data-ppt-chart") ||
        el.getAttribute("data-ppt-chart-type") ||
        (data && data.type)
      );
      if (!kind) return { ok: false, reason: "missing or unsupported chart type" };
      if (!data || typeof data !== "object") return { ok: false, reason: "missing or invalid chart JSON data" };

      const labels = Array.isArray(data.labels) ? data.labels.map(item => String(item)) : [];
      let series = [];
      if (Array.isArray(data.series)) {
        series = data.series;
      } else if (Array.isArray(data.values)) {
        series = [{ name: data.name || el.getAttribute("aria-label") || "Series 1", values: data.values }];
      }
      let valueIssue = "";
      series = series.map((item, seriesIndex) => {
        const rawValues = Array.isArray(item && item.values) ? item.values : [];
        const values = rawValues.map(value => Number(value));
        const badValueIndex = values.findIndex(value => !Number.isFinite(value));
        if (badValueIndex >= 0 && !valueIssue) {
          valueIssue = `chart series ${seriesIndex + 1} has a non-numeric value at index ${badValueIndex + 1}`;
        }
        return {
          name: String(item && item.name ? item.name : `Series ${seriesIndex + 1}`),
          labels: Array.isArray(item && item.labels) ? item.labels.map(label => String(label)) : labels,
          values,
        };
      }).filter(item => item.values.length > 0);

      if (valueIssue) return { ok: false, reason: valueIssue };
      if (series.length === 0) return { ok: false, reason: "chart data has no numeric series values" };
      if (kind === "pie" && series.length > 1) series = [series[0]];
      const firstMismatched = series.findIndex(item => item.labels.length !== item.values.length);
      if (firstMismatched >= 0) {
        return {
          ok: false,
          reason: `chart series ${firstMismatched + 1} labels length (${series[firstMismatched].labels.length}) does not match values length (${series[firstMismatched].values.length})`,
        };
      }
      if ((kind === "bar" || kind === "line") && !series.every(item => item.labels.length > 0)) {
        return { ok: false, reason: "bar/line chart data must include labels for every value" };
      }
      if (kind === "pie" && !series[0].labels.length) {
        return { ok: false, reason: "pie chart data must include labels for every value" };
      }

      return {
        ok: true,
        kind,
        title: String(data.title || el.getAttribute("data-ppt-chart-title") || ""),
        showLegend: data.showLegend !== false,
        showValue: Boolean(data.showValue),
        labels,
        colors: Array.isArray(data.colors) ? data.colors.map(item => String(item).replace(/^#/, "")) : [],
        series,
      };
    }

    function chartInfo(el, chartIndex) {
      const payload = chartPayloadFor(el);
      return {
        index: chartIndex,
        source: descriptorFor(el),
        locator: `data-pptx-chart-index="${index}-${chartIndex}"`,
        rect: rectFor(el),
        order: domOrder(el),
        ...layerInfo(el),
        ...payload,
      };
    }

    function strictErrorsFor(slideEl, slideBox) {
      if (!strictAuthoring) return [];
      const errors = [];
      const scrollWidth = Math.max(slideEl.scrollWidth || 0, slideBox.width);
      const scrollHeight = Math.max(slideEl.scrollHeight || 0, slideBox.height);
      if (scrollWidth > slideBox.width + 1 || scrollHeight > slideBox.height + 1) {
        errors.push(`Slide content overflows ${Math.max(0, scrollWidth - slideBox.width).toFixed(0)}px horizontally and ${Math.max(0, scrollHeight - slideBox.height).toFixed(0)}px vertically.`);
      }

      Array.from(slideEl.querySelectorAll("div, section, article, aside, header, footer")).forEach(el => {
        if (!visible(el) || textExcluded(el)) return;
        Array.from(el.childNodes).forEach(node => {
          if (node.nodeType === Node.TEXT_NODE && node.textContent.trim()) {
            errors.push(`<${el.tagName.toLowerCase()}> contains unwrapped text "${node.textContent.trim().slice(0, 50)}". Wrap it in <p> or heading tags for editable PPT text.`);
          }
        });
        const style = window.getComputedStyle(el);
        if (style.backgroundImage && style.backgroundImage !== "none") {
          errors.push(`<${el.tagName.toLowerCase()}> uses background-image. Use <img> or mark the element as a visual snapshot.`);
        }
      });

      Array.from(slideEl.querySelectorAll("h1, h2, h3, h4, h5, h6, p, li, blockquote, figcaption, small")).forEach(el => {
        if (!visible(el) || textExcluded(el)) return;
        const style = window.getComputedStyle(el);
        const hasBg = !transparentBackground(style.backgroundColor);
        const hasBorder = ["Top", "Right", "Bottom", "Left"].some(side => parseFloat(style[`border${side}Width`]) > 0);
        const hasShadow = style.boxShadow && style.boxShadow !== "none";
        if (hasBg || hasBorder || hasShadow) {
          errors.push(`<${el.tagName.toLowerCase()}> has ${hasBg ? "background" : hasBorder ? "border" : "shadow"}. Put visual styling on a wrapper div.`);
        }
        if (/^[•\-\*▪▸○●◆◇■□]\s/.test(textValue(el).trimStart()) && !/^LI$/i.test(el.tagName)) {
          errors.push(`<${el.tagName.toLowerCase()}> starts with a manual bullet. Use <ul><li>...</li></ul>.`);
        }
      });

      Array.from(slideEl.querySelectorAll("[data-pptx-merge='true']")).forEach(el => {
        if (el.querySelector("[data-pptx-merge='true']")) {
          errors.push("Nested data-pptx-merge containers are not supported.");
        }
        if (!el.querySelector("h1, h2, h3, h4, h5, h6, p, li, blockquote, figcaption, small")) {
          errors.push("data-pptx-merge container has no text block children.");
        }
      });

      Array.from(slideEl.querySelectorAll("table")).forEach((tableEl, tableIndex) => {
        if (!visible(tableEl)) return;
        const rows = Array.from(tableEl.rows).filter(row => visible(row));
        const columnCounts = rows.map(row => Array.from(row.cells)
          .reduce((sum, cell) => sum + Math.max(1, cell.colSpan || 1), 0));
        const nonZeroCounts = columnCounts.filter(count => count > 0);
        const maxColumns = Math.max(0, ...nonZeroCounts);
        const minColumns = Math.min(...nonZeroCounts);
        const hasRowSpan = rows.some(row => Array.from(row.cells)
          .some(cell => Math.max(1, cell.rowSpan || 1) > 1));
        if (hasRowSpan) {
          errors.push(`table ${tableIndex + 1} uses rowspan; use a simpler semantic table or --visual-tables for strict/final export.`);
        }
        if (nonZeroCounts.length > 1 && maxColumns !== minColumns) {
          errors.push(`table ${tableIndex + 1} has inconsistent effective column counts (${nonZeroCounts.join(", ")}); normalize the table grid or use --visual-tables.`);
        }
      });

      return errors;
    }

    function tableInfo(tableEl, tableIndex) {
      tableEl.setAttribute("data-pptx-native-table", `${index}-${tableIndex}`);
      const rows = Array.from(tableEl.rows).filter(row => visible(row));
      const tableRect = rectFor(tableEl);
      const rowHeights = rows.map(row => rectFor(row).height);

      function dominantTextElement(cell) {
        const cellText = textValue(cell);
        if (!cellText) return null;
        const candidates = Array.from(cell.querySelectorAll("*"))
          .filter(el => visible(el) && hasText(el));
        return candidates.find(el => textValue(el) === cellText) || null;
      }

      const colWidths = [];
      const occupancy = [];
      const rowInfos = rows.map((row, rowIndex) => {
        occupancy[rowIndex] = occupancy[rowIndex] || [];
        let colIndex = 0;
        const cells = Array.from(row.cells).map(cell => {
          while (occupancy[rowIndex][colIndex]) colIndex += 1;
          const colSpan = Math.max(1, cell.colSpan || 1);
          const rowSpan = Math.max(1, cell.rowSpan || 1);
          const rect = rectFor(cell);
          const widthPerCol = rect.width > 0 ? rect.width / colSpan : 0;
          for (let c = 0; c < colSpan; c++) {
            const targetCol = colIndex + c;
            colWidths[targetCol] = Math.max(colWidths[targetCol] || 0, widthPerCol);
          }
          for (let r = 0; r < rowSpan; r++) {
            const targetRow = rowIndex + r;
            occupancy[targetRow] = occupancy[targetRow] || [];
            for (let c = 0; c < colSpan; c++) {
              occupancy[targetRow][colIndex + c] = true;
            }
          }
          const textSource = dominantTextElement(cell) || cell;
          const info = {
            text: applyTextTransform(textValue(cell), styleFor(textSource).textTransform),
            rect,
            isHeader: cell.tagName.toUpperCase() === "TH",
            colSpan,
            rowSpan,
            gridCol: colIndex,
            style: styleFor(cell),
            textStyle: styleFor(textSource),
          };
          colIndex += colSpan;
          return info;
        });
        return { cells, gridColumnCount: Math.max(colIndex, occupancy[rowIndex].length) };
      });

      const gridColumnCount = Math.max(
        colWidths.length,
        ...rowInfos.map(row => row.gridColumnCount),
        0
      );
      if (gridColumnCount > 0) {
        const fallback = tableRect.width / gridColumnCount;
        for (let i = 0; i < gridColumnCount; i++) {
          if (!Number.isFinite(colWidths[i]) || colWidths[i] <= 0) colWidths[i] = fallback;
        }
      }

      return {
        index: tableIndex,
        source: descriptorFor(tableEl),
        rect: tableRect,
        order: domOrder(tableEl),
        ...layerInfo(tableEl),
        colWidths,
        rowHeights,
        gridColumnCount,
        hasMergedCells: rowInfos.some(row => row.cells.some(cell => cell.colSpan > 1 || cell.rowSpan > 1)),
        rows: rowInfos,
      };
    }

    function listDepthFor(liEl) {
      let depth = 0;
      let node = liEl.parentElement;
      while (node && node !== slide) {
        if (/^(UL|OL)$/i.test(node.tagName)) depth += 1;
        node = node.parentElement;
      }
      return Math.max(0, depth - 1);
    }

    function listInfoFor(el) {
      if (!/^LI$/i.test(el.tagName)) return null;
      const listParent = el.parentElement && /^(UL|OL)$/i.test(el.parentElement.tagName)
        ? el.parentElement
        : null;
      if (!listParent) return null;
      const siblingItems = Array.from(listParent.children).filter(child => /^LI$/i.test(child.tagName));
      const startAt = /^OL$/i.test(listParent.tagName)
        ? (parseInt(listParent.getAttribute("start") || "1", 10) || 1) + Math.max(0, siblingItems.indexOf(el))
        : 1;
      return {
        type: /^OL$/i.test(listParent.tagName) ? "number" : "bullet",
        depth: listDepthFor(el),
        startAt,
      };
    }

    const slide = document.querySelector(`[data-pptx-slide-index="${index}"]`);
    if (!slide) throw new Error(`Slide ${index + 1} was not found.`);
    orderedElements = Array.from(slide.querySelectorAll("*"));

    const slideRect = rectFor(slide);
    const slideStyle = window.getComputedStyle(slide);
    const slideBackgroundColor = solidColor(slideStyle.backgroundColor);
    let strictErrors = strictErrorsFor(slide, slideRect);
    const tables = nativeTables
      ? Array.from(slide.querySelectorAll("table")).filter(el => visible(el)).map(tableInfo)
      : [];
    const placeholders = Array.from(slide.querySelectorAll(".placeholder, [data-ppt-placeholder]"))
      .filter(el => visible(el))
      .filter(el => !el.hasAttribute("data-ppt-chart"))
      .map((el, placeholderIndex) => ({
        id: el.id || el.getAttribute("data-ppt-placeholder") || `placeholder-${placeholderIndex + 1}`,
        rect: rectFor(el),
      }));

    const chartEls = Array.from(slide.querySelectorAll("[data-ppt-chart]"))
      .filter(el => visible(el) && el !== slide)
      .filter(el => !el.closest("[data-ppt-no-chart], [aria-hidden='true']"));
    chartEls.forEach((el, chartIndex) => {
      el.setAttribute("data-pptx-chart-index", `${index}-${chartIndex}`);
    });
    const charts = chartEls.map(chartInfo);
    const validChartEls = chartEls.filter((_, chartIndex) => charts[chartIndex] && charts[chartIndex].ok !== false);
    const invalidCharts = charts.filter(chart => chart && chart.ok === false);
    if (invalidCharts.length > 0) {
      strictErrors = strictErrors.concat(invalidCharts.map(chart =>
        `${chart.source} has data-ppt-chart but cannot be converted to a native chart: ${chart.reason || "invalid chart data"}.`
      ));
    }

    let backgroundEls = [];
    if (moduleScreenshots && backgroundSelector) {
      const rawBackgrounds = Array.from(slide.querySelectorAll(backgroundSelector))
        .filter(el => visible(el) && el !== slide && !el.closest("table"));
      backgroundEls = rawBackgrounds.filter(el => !rawBackgrounds.some(other => other !== el && other.contains(el)));
    }
    backgroundEls.forEach((el, bgIndex) => {
      el.setAttribute("data-pptx-background-index", `${index}-${bgIndex}`);
    });

    let snapshotEls = [];
    let bypassedSnapshotEls = [];
    if (moduleScreenshots && snapshotSelector) {
      const explicitRaw = Array.from(slide.querySelectorAll(snapshotSelector))
        .filter(el => visible(el) && el !== slide && (!nativeTables || !el.closest("table")))
        .filter(el => !backgroundEls.some(bg => bg === el || bg.contains(el)));
      bypassedSnapshotEls = explicitRaw.filter(shouldBypassSnapshotForNativeShape);
      bypassedSnapshotEls.forEach(el => el.setAttribute("data-pptx-bypassed-snapshot", "1"));
      const explicit = explicitRaw.filter(el => !bypassedSnapshotEls.includes(el));
      const autoSelector = nativeTables
        ? "div, section, article, aside, header, footer, figure, img, svg, canvas, video, [role='img']"
        : "div, section, article, aside, header, footer, figure, table, img, svg, canvas, video, [role='img']";
      const automatic = autoSnapshots
        ? Array.from(slide.querySelectorAll(autoSelector))
          .filter(el => visible(el) && isAutoSnapshotCandidate(el))
          .filter(el => !backgroundEls.some(bg => bg === el || bg.contains(el)))
        : [];
      const raw = Array.from(new Set([...explicit, ...automatic]));
      snapshotEls = raw.filter(el => hasOwnVisualSurface(el) || !raw.some(other => other !== el && other.contains(el)))
        .filter(el => !tables.some(table => table.rect.left >= rectFor(el).left &&
          table.rect.right <= rectFor(el).right &&
          table.rect.top >= rectFor(el).top &&
          table.rect.bottom <= rectFor(el).bottom &&
          /^TABLE$/i.test(el.tagName)));
    }
    snapshotEls.forEach((el, shotIndex) => {
      el.setAttribute("data-pptx-shot-index", `${index}-${shotIndex}`);
    });

    const capturedRoots = [...backgroundEls, ...snapshotEls, ...validChartEls];
    const isInCapturedRoot = el => capturedRoots.some(root => root === el || root.contains(el));

    const shapeSelectorCandidates = shapeSelector ? Array.from(slide.querySelectorAll(shapeSelector)) : [];
    const nativeShapeCandidates = Array.from(new Set([
      ...shapeSelectorCandidates,
      ...Array.from(slide.querySelectorAll("div, section, article, aside, header, footer, figure, span, hr")),
    ]));
    const shapeEls = moduleScreenshots
      ? nativeShapeCandidates
        .filter(el => visible(el) && isNativeShapeCandidate(el))
        .filter(el => !isInCapturedRoot(el))
      : [];
    shapeEls.forEach((el, shapeIndex) => {
      el.setAttribute("data-pptx-shape-index", `${index}-${shapeIndex}`);
    });

    const imageEls = moduleScreenshots
      ? Array.from(slide.querySelectorAll("img"))
        .filter(el => visible(el) && el !== slide)
        .filter(el => !el.closest("[data-ppt-no-image], [aria-hidden='true']"))
        .filter(el => (!nativeTables || !el.closest("table")))
        .filter(el => !isInCapturedRoot(el))
      : [];
    imageEls.forEach((el, imageIndex) => {
      el.setAttribute("data-pptx-image-index", `${index}-${imageIndex}`);
    });

    const iconEls = moduleScreenshots
      ? Array.from(slide.querySelectorAll("svg"))
        .filter(el => visible(el) && el !== slide)
        .filter(el => !el.closest("[data-ppt-no-icon], [data-ppt-no-image]"))
        .filter(el => (!nativeTables || !el.closest("table")))
        .filter(el => !isInCapturedRoot(el))
      : [];
    iconEls.forEach((el, iconIndex) => {
      el.setAttribute("data-pptx-icon-index", `${index}-${iconIndex}`);
    });

    let textEls = [];
    const mergeEls = editableText
      ? Array.from(slide.querySelectorAll("[data-pptx-merge='true']"))
        .filter(el => visible(el) && hasText(el) && !textExcluded(el))
      : [];
    if (editableText) {
      const semantic = Array.from(slide.querySelectorAll(textSelector));
      const leafContainers = Array.from(slide.querySelectorAll("div, section, article, aside, header, footer"))
        .filter(isLeafTextDiv);
      const all = Array.from(new Set([...semantic, ...leafContainers]))
        .filter(el => visible(el) && hasText(el) && !textExcluded(el))
        .filter(el => !validChartEls.some(chartEl => chartEl === el || chartEl.contains(el)))
        .filter(el => !mergeEls.some(mergeEl => mergeEl !== el && mergeEl.contains(el)));

      textEls = Array.from(new Set([...mergeEls, ...all]))
        .filter(el => !all.some(other => other !== el && other.contains(el) && !mergeEls.includes(el)));
    }

    const texts = textEls.map((el, textIndex) => {
      el.setAttribute("data-pptx-text-index", `${index}-${textIndex}`);
      const isMerged = el.matches("[data-pptx-merge='true']");
      const style = styleFor(el);
      const rect = contentRectFor(el);
      const runs = isMerged ? blockRichTextRunsFor(el) : richTextRunsFor(el);
      return {
        text: applyTextTransform(textValue(el), style.textTransform),
        source: descriptorFor(el),
        locator: `data-pptx-text-index="${index}-${textIndex}"`,
        rect,
        order: domOrder(el),
        ...layerInfo(el),
        runs,
        style,
        merged: isMerged,
        list: listInfoFor(el),
        reason: el.hasAttribute("data-ppt-text") ? "data-ppt-text"
          : isMerged ? "data-pptx-merge"
          : "leaf text node",
      };
    }).filter(item => item.text && item.rect.width > 1 && item.rect.height > 1);

    // Intentionally-excluded regions: feed the manifest and the debug overlay
    // (red boxes) so authors can see what was skipped.
    const skippedEls = Array.from(slide.querySelectorAll("[data-ppt-no-edit], [data-ppt-no-text], [aria-hidden='true']"))
      .filter(el => visible(el) && el !== slide && !el.hasAttribute("data-pptx-icon-index"));
    const skippedRoots = skippedEls.filter(el => !skippedEls.some(other => other !== el && other.contains(el)));
    const skipped = skippedRoots.map(el => {
      let reason = "data-ppt-no-edit";
      if (el.hasAttribute("aria-hidden")) reason = "aria-hidden";
      else if (el.hasAttribute("data-ppt-no-text")) reason = "data-ppt-no-text";
      return { source: descriptorFor(el), rect: rectFor(el), reason };
    });

    // DOM-truth character counts for the editability (text-lift) metric.
    // editableChars uses the SAME countChars helper as the denominator, so the
    // numerator is a consistent subset and the ratio stays in [0,1] by
    // construction, rather than relying on a clamp to hide a counting mismatch.
    const totalVisibleChars = countChars(slide, false);
    const excludedChars = countChars(slide, true);
    const editableChars = textEls.reduce((n, el) => n + countChars(el, false), 0)
      + (nativeTables
        ? Array.from(slide.querySelectorAll("table")).filter(visible).reduce((n, el) => n + countChars(el, false), 0)
        : 0);

    return {
      slideRect,
      slideBackgroundColor,
      backgrounds: backgroundEls.map((el, bgIndex) => ({
        index: bgIndex,
        source: descriptorFor(el),
        locator: `data-pptx-background-index="${index}-${bgIndex}"`,
        rect: rectFor(el),
        reason: el.hasAttribute("data-ppt-background") ? "data-ppt-background" : "background selector",
      })),
      snapshots: snapshotEls.map((el, shotIndex) => {
        const isExplicit = el.hasAttribute("data-ppt-component") ||
          el.hasAttribute("data-ppt-snapshot") || el.hasAttribute("data-ppt-module");
        const rect = rectFor(el);
        const areaRatio = areaRatioFor(rect);
        return {
          index: shotIndex,
          source: descriptorFor(el),
          locator: `data-pptx-shot-index="${index}-${shotIndex}"`,
          rect,
          order: domOrder(el),
          ...layerInfo(el),
          areaRatio,
          large: areaRatio >= 0.8,
          allowLarge: allowsLargeSnapshot(el),
          containsText: hasText(el),
          reason: isExplicit ? "snapshot selector" : "auto visual surface",
        };
      }),
      bypassedSnapshots: bypassedSnapshotEls.map(el => ({
        source: descriptorFor(el),
        rect: rectFor(el),
        areaRatio: areaRatioFor(rectFor(el)),
        reason: "simple snapshot marker bypassed for native shape",
      })),
      shapes: shapeEls.map(nativeShapeInfo),
      images: imageEls.map(nativeImageInfo),
      icons: iconEls.map(nativeIconInfo),
      tables,
      charts,
      texts,
      placeholders,
      skipped,
      totalVisibleChars,
      excludedChars,
      editableChars,
      strictErrors,
    };
  }, {
    index,
    snapshotSelector: opts.snapshotSelector,
    shapeSelector: opts.shapeSelector,
    backgroundSelector: opts.backgroundSelector,
    textSelector: opts.textSelector,
    moduleScreenshots: opts.moduleScreenshots,
    autoSnapshots: opts.autoSnapshots,
    editableText: opts.editableText,
    nativeTables: opts.nativeTables,
    strictAuthoring: opts.strictAuthoring,
    fastImages: opts.fastImages,
    allowLargeSnapshots: opts.allowLargeSnapshots,
  });
}

async function prepareSlideForScreenshots(page, slideIndex, opts) {
  await page.evaluate(({ index, nativeTables }) => {
    const slide = document.querySelector(`[data-pptx-slide-index="${index}"]`);
    if (!slide) return;

    function hasDirectText(el) {
      return Array.from(el.childNodes).some(node =>
        node.nodeType === Node.TEXT_NODE && node.textContent.replace(/\s+/g, "").length > 0
      );
    }

    const textSelector = [
      "h1", "h2", "h3", "h4", "h5", "h6",
      "p", "span", "strong", "em", "small", "label",
      "li", "button", "a", "blockquote", "figcaption",
      "[data-ppt-text]", "[data-pptx-text-index]",
    ].join(", ");

    const textEls = new Set([
      ...Array.from(slide.querySelectorAll(textSelector)),
      ...Array.from(slide.querySelectorAll("*")).filter(hasDirectText),
    ]);

    textEls.forEach((el) => {
      if (/^(svg|path|circle|rect|line|polyline|polygon|canvas|img)$/i.test(el.tagName)) return;
      el.style.setProperty("color", "transparent", "important");
      el.style.setProperty("-webkit-text-fill-color", "transparent", "important");
      el.style.setProperty("text-shadow", "none", "important");
      el.style.setProperty("caret-color", "transparent", "important");
    });

    if (nativeTables) {
      slide.querySelectorAll("table, [data-pptx-native-table]").forEach((el) => {
        el.style.setProperty("visibility", "hidden", "important");
      });
    }
  }, { index: slideIndex, nativeTables: opts.nativeTables });
}

async function setSnapshotsVisibility(page, slideIndex, visibility) {
  await page.evaluate(({ index, visibility }) => {
    const slide = document.querySelector(`[data-pptx-slide-index="${index}"]`);
    if (!slide) return;
    slide.querySelectorAll("[data-pptx-shot-index]").forEach((el) => {
      el.style.setProperty("visibility", visibility, "important");
    });
  }, { index: slideIndex, visibility });
}

async function screenshotSnapshotLayer(page, slideIndex, snapshotIndex, outputPath) {
  await page.evaluate(({ slideIndex, snapshotIndex }) => {
    const selector = `[data-pptx-shot-index="${slideIndex}-${snapshotIndex}"]`;
    const target = document.querySelector(selector);
    if (!target) return;
    target.querySelectorAll("[data-pptx-shot-index]").forEach((el) => {
      el.setAttribute("data-pptx-layer-hidden", "1");
      el.style.setProperty("visibility", "hidden", "important");
    });
  }, { slideIndex, snapshotIndex });

  await page.locator(`[data-pptx-shot-index="${slideIndex}-${snapshotIndex}"]`)
    .screenshot({ path: outputPath, animations: "disabled" });

  await page.evaluate(({ slideIndex, snapshotIndex }) => {
    const selector = `[data-pptx-shot-index="${slideIndex}-${snapshotIndex}"]`;
    const target = document.querySelector(selector);
    if (!target) return;
    target.querySelectorAll("[data-pptx-layer-hidden='1']").forEach((el) => {
      el.style.setProperty("visibility", "visible", "important");
      el.removeAttribute("data-pptx-layer-hidden");
    });
  }, { slideIndex, snapshotIndex });
}

// 截图瘦身：把 Playwright 截出的 PNG 压到更小，避免"复制单个元素到其他 PPTX"
// 时因某张图片过大(整页背景截图可达数百 KB / 300+ppi)而拖垮目标文件——
// 即便之后删掉元素，被连带复制的 media 也清不掉。
//   - asJpeg=true(背景/整页层)：拼合到 slide 背景色后转 JPEG，无需透明，体积砍约 8 倍；
//   - asJpeg=false(模块层)：保留 PNG 透明叠加，仅做压缩 + 像素上限保护。
// resize 用 fit:inside + withoutEnlargement(只缩小不放大，不改几何中心)，
// 因此 addImage 的摆放坐标与尺寸完全不受影响。sharp 缺失时原样返回(降级)。
async function optimizeScreenshot(rawPath, { bgHex = "#ffffff", asJpeg = false, maxEdge = 2000 } = {}) {
  if (!sharp) return rawPath;
  let pipe = sharp(rawPath).resize({
    width: maxEdge,
    height: maxEdge,
    fit: "inside",
    withoutEnlargement: true,
  });
  let outPath = rawPath;
  if (asJpeg) {
    pipe = pipe.flatten({ background: bgHex }).jpeg({ quality: 85 });
    outPath = rawPath.replace(/\.png$/i, ".jpg");
  } else {
    pipe = pipe.png({ compressionLevel: 9 });
  }
  const tmp = `${outPath}.tmp`;
  await pipe.toFile(tmp);
  fs.renameSync(tmp, outPath);
  if (outPath !== rawPath) fs.unlinkSync(rawPath);
  return outPath;
}

async function captureSlideImages(page, slideIndex, analysis, assetsDir, opts) {
  const backgrounds = [];
  const modules = [];
  const pictures = [];
  const iconFallbacks = [];
  const screenshotImages = [];
  const fallbackIcons = (analysis.icons || []).filter(item => item.fallback);

  for (const image of analysis.images || []) {
    const input = image.direct ? imageInputFromSource(image.src) : null;
    if (input) {
      pictures.push({
        ...input,
        rect: image.rect,
        order: image.order,
        zOrder: image.zOrder,
        zSource: image.zSource,
        style: image.style || {},
        direct: true,
        sizingMode: image.sizingMode || "",
        naturalWidth: image.naturalWidth || 0,
        naturalHeight: image.naturalHeight || 0,
      });
    } else {
      screenshotImages.push(image);
    }
  }

  const needsScreenshots = !opts.moduleScreenshots ||
    (analysis.backgrounds || []).length > 0 ||
    (analysis.snapshots || []).length > 0 ||
    screenshotImages.length > 0 ||
    fallbackIcons.length > 0;
  if (!needsScreenshots) return { backgrounds, modules, pictures, iconFallbacks };

  await prepareSlideForScreenshots(page, slideIndex, opts);
  const bgHexValue = "#" + (analysis.slideBackgroundColor ? normalizeColor(analysis.slideBackgroundColor) : "ffffff");

  // 背景图 flatten 到 slide 背景色：视觉上等价于原来的透明叠加(背景本就压在该色之上)。
  const bgHex = "#" + (analysis.slideBackgroundColor ? normalizeColor(analysis.slideBackgroundColor) : "ffffff");

  if (!opts.moduleScreenshots) {
    const slideLocator = page.locator(`[data-pptx-slide-index="${slideIndex}"]`);
    const fullSlidePath = path.join(assetsDir, `slide_${String(slideIndex + 1).padStart(2, "0")}_full.png`);
    await slideLocator.screenshot({ path: fullSlidePath, animations: "disabled" });
    const optimized = await optimizeScreenshot(fullSlidePath, { bgHex: bgHexValue, asJpeg: true });
    backgrounds.push({ path: optimized, rect: analysis.slideRect });
    return { backgrounds, modules: [], pictures: [], iconFallbacks: [] };
  }

  for (const background of analysis.backgrounds) {
    const backgroundPath = path.join(
      assetsDir,
      `slide_${String(slideIndex + 1).padStart(2, "0")}_background_${String(background.index + 1).padStart(2, "0")}.png`
    );
    await page.locator(`[data-pptx-background-index="${slideIndex}-${background.index}"]`)
      .screenshot({ path: backgroundPath, animations: "disabled" });
    const optimized = await optimizeScreenshot(backgroundPath, { bgHex: bgHexValue, asJpeg: true });
    backgrounds.push({ path: optimized, rect: background.rect });
  }

  for (const snapshot of analysis.snapshots) {
    const modulePath = path.join(
      assetsDir,
      `slide_${String(slideIndex + 1).padStart(2, "0")}_module_${String(snapshot.index + 1).padStart(2, "0")}.png`
    );
    await screenshotSnapshotLayer(page, slideIndex, snapshot.index, modulePath);
    const optimized = await optimizeScreenshot(modulePath, { bgHex: bgHexValue, asJpeg: false });
    modules.push({ path: optimized, rect: snapshot.rect, order: snapshot.order, zOrder: snapshot.zOrder, zSource: snapshot.zSource });
  }

  for (const image of screenshotImages) {
    const imagePath = path.join(
      assetsDir,
      `slide_${String(slideIndex + 1).padStart(2, "0")}_image_${String(image.index + 1).padStart(2, "0")}.png`
    );
    await page.locator(`[data-pptx-image-index="${slideIndex}-${image.index}"]`)
      .screenshot({ path: imagePath, animations: "disabled" });
    const optimized = await optimizeScreenshot(imagePath, { bgHex: bgHexValue, asJpeg: false });
    pictures.push({ path: optimized, rect: image.rect, order: image.order, zOrder: image.zOrder, zSource: image.zSource, style: image.style || {} });
  }

  for (const icon of fallbackIcons) {
    const iconPath = path.join(
      assetsDir,
      `slide_${String(slideIndex + 1).padStart(2, "0")}_icon_${String(icon.index + 1).padStart(2, "0")}.png`
    );
    await page.locator(`[data-pptx-icon-index="${slideIndex}-${icon.index}"]`)
      .screenshot({ path: iconPath, animations: "disabled" });
    const optimized = await optimizeScreenshot(iconPath, { bgHex: bgHexValue, asJpeg: false });
    iconFallbacks.push({ path: optimized, rect: icon.rect, order: icon.order, zOrder: icon.zOrder, zSource: icon.zSource, style: {} });
  }

  return { backgrounds, modules, pictures, iconFallbacks };
}

function alphaToTransparency(alpha) {
  const bounded = Number.isFinite(alpha) ? clamp(alpha, 0, 1) : 1;
  return clamp(Math.round((1 - bounded) * 100), 0, 100);
}

function nativeLineWidthPt(px, slideRect) {
  const width = Number.isFinite(px) && px > 0 ? px : 1;
  return clamp(pxToPt(width, slideRect), 0.25, 8);
}

function shadowOptions(shadow, slideRect) {
  if (!shadow || !Number.isFinite(shadow.alpha) || shadow.alpha <= 0) return null;
  const offsetPx = Math.hypot(shadow.offsetX || 0, shadow.offsetY || 0);
  let angle = Math.atan2(shadow.offsetY || 0, shadow.offsetX || 0) * (180 / Math.PI);
  if (!Number.isFinite(angle)) angle = 90;
  if (angle < 0) angle += 360;
  return {
    type: "outer",
    color: normalizeColor(shadow.color),
    opacity: clamp(shadow.alpha, 0, 1),
    blur: clamp(pxToPt(shadow.blur || 0, slideRect), 0, 100),
    offset: clamp(pxToPt(offsetPx, slideRect), 0, 200),
    angle: clamp(Math.round(angle), 0, 359),
    rotateWithShape: false,
  };
}

function lineDashForCssStyle(style) {
  if (style === "dashed") return "dash";
  if (style === "dotted") return "sysDot";
  if (style === "double") return "lgDash";
  return "solid";
}

function normalizeLineDashType(value) {
  const key = String(value || "").trim().toLowerCase();
  const map = {
    solid: "solid",
    dash: "dash",
    dashed: "dash",
    dot: "sysDot",
    dotted: "sysDot",
    sysdot: "sysDot",
    sysdash: "sysDash",
    dashdot: "dashDot",
    lgdash: "lgDash",
    longdash: "lgDash",
    lgdashdot: "lgDashDot",
    lgdashdotdot: "lgDashDotDot",
  };
  return map[key] || "";
}

function lineDashForSvgDasharray(value) {
  const raw = String(value || "").trim();
  if (!raw || raw === "none") return "solid";
  const nums = (raw.match(/\d*\.?\d+/g) || []).map(Number).filter(Number.isFinite);
  if (nums.length >= 2) {
    const dash = nums[0];
    const gap = nums[1];
    if (dash <= 2 && gap >= 2) return "sysDot";
    if (dash >= gap * 2) return "lgDash";
    if (nums.length >= 4) return "dashDot";
  }
  return "dash";
}

function normalizeLineArrowType(value) {
  const key = String(value || "").trim().toLowerCase();
  const map = {
    none: "none",
    arrow: "arrow",
    triangle: "triangle",
    stealth: "stealth",
    diamond: "diamond",
    oval: "oval",
  };
  return map[key] || "";
}

function nativeShapeType(pres, shapeType) {
  if (shapeType === "roundRect") return pres.shapes.ROUNDED_RECTANGLE;
  if (shapeType === "oval") return pres.shapes.OVAL;
  if (shapeType === "line") return pres.shapes.LINE;
  return pres.shapes.RECTANGLE;
}

function sourcePointToPpt(point, slideRect) {
  const { x: sx, y: sy } = slideScale(slideRect);
  return {
    x: clamp((point.x - slideRect.left) * sx, 0, SLIDE_W_IN),
    y: clamp((point.y - slideRect.top) * sy, 0, SLIDE_H_IN),
  };
}

function sourcePointsRect(points) {
  const xs = points.map(point => point.x);
  const ys = points.map(point => point.y);
  const left = Math.min(...xs);
  const right = Math.max(...xs);
  const top = Math.min(...ys);
  const bottom = Math.max(...ys);
  return { left, top, width: right - left, height: bottom - top, right, bottom };
}

function lineOptionsFromPaint(paint, slideRect) {
  const source = paint || {};
  const color = source.strokeColor || source.fillColor || "rgb(0,0,0)";
  const alpha = source.strokeColor ? source.strokeAlpha : source.fillAlpha;
  const options = {
    color: normalizeColor(color),
    width: nativeLineWidthPt(source.strokeWidth || 1.5, slideRect),
    transparency: alphaToTransparency(alpha),
    dashType: normalizeLineDashType(source.dashType) || lineDashForSvgDasharray(source.strokeDasharray),
  };
  const beginArrowType = normalizeLineArrowType(source.beginArrowType);
  const endArrowType = normalizeLineArrowType(source.endArrowType);
  if (beginArrowType) options.beginArrowType = beginArrowType;
  if (endArrowType) options.endArrowType = endArrowType;
  return options;
}

function fillOptionsFromPaint(paint) {
  const source = paint || {};
  if (source.fillColor && source.fillAlpha > 0) {
    return {
      color: normalizeColor(source.fillColor),
      transparency: alphaToTransparency(source.fillAlpha),
    };
  }
  return { color: "FFFFFF", transparency: 100 };
}

function addLineSegment(slide, pres, p1, p2, paint, slideRect) {
  const a = sourcePointToPpt(p1, slideRect);
  const b = sourcePointToPpt(p2, slideRect);
  const w = b.x - a.x;
  const h = b.y - a.y;
  if (Math.abs(w) < 0.001 && Math.abs(h) < 0.001) return;
  slide.addShape(pres.shapes.LINE, {
    x: a.x,
    y: a.y,
    w,
    h,
    line: lineOptionsFromPaint(paint, slideRect),
  });
}

function addCustomPolyline(slide, pres, primitive, slideRect) {
  const points = primitive.points || [];
  if (points.length < 2) return;
  const sourceRect = sourcePointsRect(points);
  if (sourceRect.width < 1 || sourceRect.height < 1) {
    for (let i = 1; i < points.length; i++) addLineSegment(slide, pres, points[i - 1], points[i], primitive.paint, slideRect);
    if (primitive.closed) addLineSegment(slide, pres, points[points.length - 1], points[0], primitive.paint, slideRect);
    return;
  }
  const rect = toPptRect(sourceRect, slideRect);
  if (!pptRectIsUsable(rect)) return;
  const scale = slideScale(slideRect);
  const customPoints = points.map((point, index) => ({
    x: (point.x - sourceRect.left) * scale.x,
    y: (point.y - sourceRect.top) * scale.y,
    ...(index === 0 ? { moveTo: true } : {}),
  }));
  if (primitive.closed) customPoints.push({ close: true });
  slide.addShape(pres.shapes.CUSTOM_GEOMETRY, {
    x: rect.x,
    y: rect.y,
    w: rect.w,
    h: rect.h,
    points: customPoints,
    fill: primitive.closed ? fillOptionsFromPaint(primitive.paint) : { color: "FFFFFF", transparency: 100 },
    line: lineOptionsFromPaint(primitive.paint, slideRect),
  });
}

function addNativeIconPrimitive(slide, pres, primitive, slideRect) {
  if (!primitive) return;
  if (primitive.kind === "polyline") {
    addCustomPolyline(slide, pres, primitive, slideRect);
    return;
  }
  const rect = toPptRect(primitive.rect, slideRect);
  if (!pptRectIsUsable(rect)) return;
  const type = primitive.kind === "oval"
    ? pres.shapes.OVAL
    : primitive.kind === "roundRect"
      ? pres.shapes.ROUNDED_RECTANGLE
      : pres.shapes.RECTANGLE;
  const options = {
    x: rect.x,
    y: rect.y,
    w: rect.w,
    h: rect.h,
    fill: fillOptionsFromPaint(primitive.paint),
    line: lineOptionsFromPaint(primitive.paint, slideRect),
  };
  if (primitive.kind === "roundRect" && primitive.radiusPx > 0) {
    const scale = slideScale(slideRect);
    options.rectRadius = Math.min(rect.w, rect.h, primitive.radiusPx * ((scale.x + scale.y) / 2));
  }
  slide.addShape(type, options);
}

function addNativeIcon(slide, pres, icon, slideRect) {
  if (!icon || icon.fallback) return;
  (icon.primitives || []).forEach(primitive => addNativeIconPrimitive(slide, pres, primitive, slideRect));
}

function addNativeShape(slide, pres, item, slideRect) {
  const rect = toPptRect(item.rect, slideRect);
  if (!pptRectIsUsable(rect)) return;

  const style = item.style || {};
  const fillColor = style.backgroundColor ? normalizeColor(style.backgroundColor) : "";
  const borderColor = style.borderColor ? normalizeColor(style.borderColor) : "";
  const shape = nativeShapeType(pres, item.shapeType);

  if (item.shapeType === "line") {
    const horizontal = item.rect.width >= item.rect.height;
    const lineColor = borderColor || fillColor || "000000";
    const alpha = borderColor ? style.borderAlpha : style.fillAlpha;
    const lineOptions = {
      color: lineColor,
      width: nativeLineWidthPt(style.borderWidth || Math.min(item.rect.width, item.rect.height), slideRect),
      dashType: normalizeLineDashType(style.dashType) || lineDashForCssStyle(style.borderStyle),
      transparency: alphaToTransparency(alpha),
    };
    const beginArrowType = normalizeLineArrowType(style.beginArrowType);
    const endArrowType = normalizeLineArrowType(style.endArrowType);
    if (beginArrowType) lineOptions.beginArrowType = beginArrowType;
    if (endArrowType) lineOptions.endArrowType = endArrowType;
    slide.addShape(shape, {
      x: horizontal ? rect.x : rect.x + rect.w / 2,
      y: horizontal ? rect.y + rect.h / 2 : rect.y,
      w: horizontal ? rect.w : 0,
      h: horizontal ? 0 : rect.h,
      line: lineOptions,
      ...(shadowOptions(style.shadow, slideRect) ? { shadow: shadowOptions(style.shadow, slideRect) } : {}),
      ...(Number.isFinite(style.rotate) && Math.abs(style.rotate) >= 0.01 ? { rotate: style.rotate } : {}),
    });
    return;
  }

  const hasFill = Boolean(fillColor) && style.fillAlpha > 0;
  const hasBorder = Boolean(borderColor) && style.borderWidth > 0 && style.borderAlpha > 0;
  const options = {
    x: rect.x,
    y: rect.y,
    w: rect.w,
    h: rect.h,
    fill: hasFill
      ? { color: fillColor, transparency: alphaToTransparency(style.fillAlpha) }
      : { color: "FFFFFF", transparency: 100 },
    line: hasBorder
      ? {
        color: borderColor,
        width: nativeLineWidthPt(style.borderWidth, slideRect),
        dashType: lineDashForCssStyle(style.borderStyle),
        transparency: alphaToTransparency(style.borderAlpha),
      }
      : { color: hasFill ? fillColor : "FFFFFF", transparency: 100 },
    ...(shadowOptions(style.shadow, slideRect) ? { shadow: shadowOptions(style.shadow, slideRect) } : {}),
    ...(Number.isFinite(style.rotate) && Math.abs(style.rotate) >= 0.01 ? { rotate: style.rotate } : {}),
  };

  if (item.shapeType === "roundRect" && style.radiusPx > 0) {
    const scale = slideScale(slideRect);
    options.rectRadius = Math.min(rect.w, rect.h, style.radiusPx * ((scale.x + scale.y) / 2));
  }

  slide.addShape(shape, options);
}

function addNativePicture(slide, item, slideRect) {
  const rect = toPptRect(item.rect, slideRect);
  if (!pptRectIsUsable(rect)) return;
  const style = item.style || {};
  const source = item.data ? { data: item.data } : { path: item.path };
  const imageOptions = {
    ...source,
    x: rect.x,
    y: rect.y,
    w: rect.w,
    h: rect.h,
    ...(shadowOptions(style.shadow, slideRect) ? { shadow: shadowOptions(style.shadow, slideRect) } : {}),
    ...(Number.isFinite(style.rotate) && Math.abs(style.rotate) >= 0.01 ? { rotate: style.rotate } : {}),
  };
  if (item.sizingMode === "cover" || item.sizingMode === "contain") {
    const naturalWidth = Number(item.naturalWidth) || 0;
    const naturalHeight = Number(item.naturalHeight) || 0;
    if (naturalWidth > 0 && naturalHeight > 0) {
      imageOptions.w = rect.w;
      imageOptions.h = Math.max(0.01, rect.w * (naturalHeight / naturalWidth));
    }
    imageOptions.sizing = {
      type: item.sizingMode,
      w: rect.w,
      h: rect.h,
    };
  }
  slide.addImage(imageOptions);
}

function chartTypeFor(pres, kind) {
  const type = String(kind || "").toLowerCase();
  if (pres.ChartType && pres.ChartType[type]) return pres.ChartType[type];
  return type;
}

function addNativeChart(slide, pres, item, slideRect, opts) {
  if (!item || item.ok === false) return;
  const rect = toPptRect(item.rect, slideRect);
  if (!pptRectIsUsable(rect)) return;
  const chartType = chartTypeFor(pres, item.kind);
  if (!chartType) return;
  const labels = Array.isArray(item.labels) ? item.labels : [];
  const data = (Array.isArray(item.series) ? item.series : [])
    .map((series, index) => ({
      name: series.name || `Series ${index + 1}`,
      labels: Array.isArray(series.labels) && series.labels.length > 0 ? series.labels : labels,
      values: Array.isArray(series.values) ? series.values : [],
    }))
    .filter(series => series.values.length > 0);
  if (data.length === 0) return;
  const fontFace = opts.forceFontFace || "Microsoft YaHei";
  const chartOptions = {
    x: rect.x,
    y: rect.y,
    w: rect.w,
    h: rect.h,
    showTitle: Boolean(item.title),
    title: item.title || "",
    showLegend: item.showLegend !== false,
    showValue: Boolean(item.showValue),
    chartColors: Array.isArray(item.colors) && item.colors.length > 0 ? item.colors : undefined,
    catAxisLabelFontFace: fontFace,
    valAxisLabelFontFace: fontFace,
    catAxisLabelFontSize: 9,
    valAxisLabelFontSize: 9,
    valAxisLineColor: "D9E2EC",
    catAxisLineColor: "D9E2EC",
    valGridLine: { color: "E5E7EB", size: 0.5 },
    showLabel: item.kind === "pie",
    showPercent: item.kind === "pie",
  };
  slide.addChart(chartType, data, chartOptions);
}

function textOptionStyle(style, slideRect, opts) {
  const fontSize = clamp(textFontSizePt(style, slideRect, opts.fontScale), 4, 96);
  const weight = String(style.fontWeight || "");
  const numericWeight = Number(weight);
  const opacity = Number.isFinite(style.opacity) ? style.opacity : 1;
  const letterSpacingPx = parseFloat(style.letterSpacing);
  const charSpacing = Number.isFinite(letterSpacingPx)
    ? Math.round(pxToPt(letterSpacingPx, slideRect) * opts.fontScale)
    : 0;

  const options = {
    fontSize,
    fontFace: opts.forceFontFace || firstFontFamily(style.fontFamily),
    color: normalizeColor(style.color),
    bold: Number.isFinite(numericWeight) ? numericWeight >= 600 : /bold/i.test(weight),
    italic: style.fontStyle === "italic" || style.fontStyle === "oblique",
    transparency: clamp(Math.round((1 - opacity) * 100), 0, 100),
  };
  if (style.textShadow) {
    const isGlow = Math.hypot(style.textShadow.offsetX || 0, style.textShadow.offsetY || 0) <= 1 &&
      (style.textShadow.blur || 0) > 0;
    if (isGlow) {
      options.glow = {
        color: normalizeColor(style.textShadow.color),
        opacity: clamp(style.textShadow.alpha, 0, 1),
        size: clamp(pxToPt(style.textShadow.blur, slideRect), 0, 100),
      };
    } else {
      const shadow = shadowOptions(style.textShadow, slideRect);
      if (shadow) options.shadow = shadow;
    }
  }
  if (charSpacing !== 0) options.charSpacing = charSpacing;
  return options;
}

function textFitOptions() {
  return {
    fit: "none",
    autoFit: false,
    shrinkTextToFit: false,
    isTextBox: true,
    wrap: true,
  };
}

function expandTextRect(rect, align, widthBuffer) {
  if (!Number.isFinite(widthBuffer) || widthBuffer <= 0) return rect;
  const extra = Math.max(rect.w * widthBuffer, 0.12);
  let x = rect.x;
  let w = rect.w + extra;

  if (align === "right") {
    x -= extra;
  } else if (align === "center") {
    x -= extra / 2;
  }

  if (x < 0) {
    w += x;
    x = 0;
  }
  if (x + w > SLIDE_W_IN) {
    w = SLIDE_W_IN - x;
  }

  return { ...rect, x, w: clampSize(w, SLIDE_W_IN - x) };
}

function listBulletOptions(item, slideRect, fontScale) {
  if (!item.list) return null;
  const depth = Math.max(0, Number(item.list.depth) || 0);
  const indent = clamp(
    textFontSizePt(item.style, slideRect, fontScale) * (1.35 + depth * 0.75),
    12,
    72
  );
  if (item.list.type === "number") {
    return {
      type: "number",
      numberType: "arabicPeriod",
      numberStartAt: Math.max(1, Number(item.list.startAt) || 1),
      indent,
    };
  }
  return {
    type: "bullet",
    indent,
  };
}

function addTextOverlay(slide, item, slideRect, opts) {
  const adjustedRect = {
    ...item.rect,
    left: item.rect.left + opts.textXNudge,
    right: item.rect.right + opts.textXNudge,
    top: item.rect.top + opts.textYNudge,
    bottom: item.rect.bottom + opts.textYNudge,
  };
  const textAlign = mapTextAlign(item.style);
  const rect = expandTextRect(toPptRect(adjustedRect, slideRect), textAlign, opts.textWidthBuffer);
  if (!pptRectIsUsable(rect)) return;

  const baseTextStyle = textOptionStyle(item.style, slideRect, opts);
  const lineSpacingMultiple = lineHeightToMultiple(item.style.lineHeight, item.style.fontSize);
  const lineCount = Math.max(1, String(item.text || "").split(/\n/).length);
  const minimumHeight = (baseTextStyle.fontSize * lineSpacingMultiple / 72) * lineCount * 1.12;
  const textHeight = Math.max(rect.h + 0.08, minimumHeight);
  const richRuns = Array.isArray(item.runs) && item.runs.length > 1
    ? item.runs.map(run => ({
      text: run.text,
      options: textOptionStyle(run.style || item.style, slideRect, opts),
    }))
    : null;
  const bullet = listBulletOptions(item, slideRect, opts.fontScale);
  const rotate = Number.isFinite(item.style.rotate) && Math.abs(item.style.rotate) >= 0.01
    ? item.style.rotate
    : 0;

  slide.addText(richRuns || item.text, {
    x: rect.x,
    y: rect.y,
    w: rect.w,
    h: textHeight,
    margin: [0, 0, 0, 0],
    breakLine: false,
    ...textFitOptions(),
    ...baseTextStyle,
    align: textAlign,
    valign: mapTextValign(item.style),
    lineSpacingMultiple,
    ...(bullet ? { bullet } : {}),
    ...(rotate ? { rotate } : {}),
  });
}

async function patchPptxTextBehavior(outputPath) {
  const JSZip = require("jszip");
  const tmpPath = `${outputPath}.tmp`;

  function addNoAutofitToTextBodies(xml) {
    return xml.replace(/<a:bodyPr([^>]*)>([\s\S]*?)<\/a:bodyPr>/g, (match, attrs, inner) => {
      if (/<a:(?:noAutofit|normAutofit|spAutoFit)\b/.test(inner)) return match;
      return `<a:bodyPr${attrs}>${inner}<a:noAutofit/></a:bodyPr>`;
    });
  }

  function patchPresentationSize(xml) {
    const cx = Math.round(SLIDE_W_IN * PPTX_EMU_PER_IN);
    const cy = Math.round(SLIDE_H_IN * PPTX_EMU_PER_IN);
    return xml.replace(/<p:sldSz\b[^>]*\/>/, `<p:sldSz cx="${cx}" cy="${cy}" type="wide"/>`);
  }

  function convertFixedLineSpacingToMultiple(xml) {
    return xml.replace(/<a:p\b[\s\S]*?<\/a:p>/g, paragraph => {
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
  }

  const zip = await JSZip.loadAsync(fs.readFileSync(outputPath));
  const files = Object.keys(zip.files);
  await Promise.all(files.map(async (fileName) => {
    const file = zip.file(fileName);
    if (!file) return;
    if (/^ppt\/slides\/slide\d+\.xml$/.test(fileName)) {
      const xml = await file.async("string");
      zip.file(fileName, convertFixedLineSpacingToMultiple(addNoAutofitToTextBodies(xml)));
    } else if (fileName === "ppt/presentation.xml") {
      const xml = await file.async("string");
      zip.file(fileName, patchPresentationSize(xml));
    }
  }));
  const buffer = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  fs.writeFileSync(tmpPath, buffer);
  fs.copyFileSync(tmpPath, outputPath);
  fs.rmSync(tmpPath, { force: true });
}

async function validatePptx(outputPath, expected) {
  const JSZip = require("jszip");
  const zip = await JSZip.loadAsync(fs.readFileSync(outputPath));
  const presentationXml = await zip.file("ppt/presentation.xml").async("string");
  const sizeMatch = presentationXml.match(/<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"[^>]*>/);
  if (!sizeMatch) throw new Error("Validation failed: missing presentation slide size.");

  const expectedCx = Math.round(SLIDE_W_IN * PPTX_EMU_PER_IN);
  const expectedCy = Math.round(SLIDE_H_IN * PPTX_EMU_PER_IN);
  const actualCx = Number(sizeMatch[1]);
  const actualCy = Number(sizeMatch[2]);
  if (actualCx !== expectedCx || actualCy !== expectedCy) {
    throw new Error(
      `Validation failed: slide size is ${actualCx}x${actualCy} EMU, expected ${expectedCx}x${expectedCy}.`
    );
  }

  const slideFiles = Object.keys(zip.files).filter(fileName => /^ppt\/slides\/slide\d+\.xml$/.test(fileName));
  if (slideFiles.length !== expected.slideCount) {
    throw new Error(`Validation failed: found ${slideFiles.length} slides, expected ${expected.slideCount}.`);
  }

  let textCount = 0;
  let tableCount = 0;
  let noAutofitCount = 0;
  for (const fileName of slideFiles) {
    const xml = await zip.file(fileName).async("string");
    textCount += (xml.match(/<a:t>/g) || []).length;
    tableCount += (xml.match(/<a:tbl>/g) || []).length;
    noAutofitCount += (xml.match(/<a:noAutofit\/>/g) || []).length;
  }

  if (expected.editableText && expected.textCount > 0 && textCount === 0) {
    throw new Error(`Validation failed: no editable text found, expected about ${expected.textCount} text boxes.`);
  }
  if (expected.tableCount > 0 && tableCount === 0) {
    throw new Error(`Validation failed: no native tables found, expected ${expected.tableCount}.`);
  }
  if (expected.editableText && expected.textCount > 0 && noAutofitCount === 0) {
    throw new Error("Validation failed: editable text bodies are missing noAutofit markers.");
  }

  return { slideCount: slideFiles.length, textCount, tableCount, noAutofitCount };
}

function tableCellOptions(cell, slideRect, opts) {
  const textStyle = cell.textStyle || cell.style;
  const fontSize = clamp(textFontSizePt(textStyle, slideRect, opts.fontScale), 4, 40);
  const weight = String(textStyle.fontWeight || "");
  const numericWeight = Number(weight);
  const options = {
    margin: 0.03,
    fontSize,
    fontFace: opts.forceFontFace || firstFontFamily(textStyle.fontFamily),
    color: normalizeColor(textStyle.color),
    bold: cell.isHeader || (Number.isFinite(numericWeight) ? numericWeight >= 600 : /bold/i.test(weight)),
    italic: textStyle.fontStyle === "italic" || textStyle.fontStyle === "oblique",
    align: mapAlign(cell.style.textAlign),
    valign: mapValign(cell.style.verticalAlign),
  };

  const fill = normalizeColor(cell.style.backgroundColor);
  if (fill && fill !== "000000" && !/rgba?\(0,\s*0,\s*0,\s*0\)/i.test(cell.style.backgroundColor || "")) {
    options.fill = { color: fill };
  }
  if (cell.colSpan > 1) options.colspan = cell.colSpan;
  if (cell.rowSpan > 1) options.rowspan = cell.rowSpan;
  return options;
}

function addNativeTable(slide, table, slideRect, opts) {
  const rect = toPptRect(table.rect, slideRect);
  if (!pptRectIsUsable(rect) || table.rows.length === 0) return;

  const rows = table.rows.map(row => row.cells.map(cell => ({
    text: cell.text,
    options: tableCellOptions(cell, slideRect, opts),
  })));
  const colW = table.colWidths.map(width => width * (SLIDE_W_IN / slideRect.width));
  const totalColW = colW.reduce((sum, width) => sum + width, 0);
  const scaledColW = totalColW > 0
    ? colW.map(width => width * (rect.w / totalColW))
    : undefined;
  const rowH = table.rowHeights.map(height => Math.max(0.08, height * (SLIDE_H_IN / slideRect.height)));

  slide.addTable(rows, {
    x: rect.x,
    y: rect.y,
    w: rect.w,
    h: rect.h,
    colW: scaledColW,
    rowH,
    margin: 0.03,
    border: { pt: 0.4, color: "D9E2EC" },
    color: "0F172A",
    valign: "middle",
    fit: "shrink",
  });
}

function updateFontStats(stats, fontSizePt) {
  if (!Number.isFinite(fontSizePt)) return;
  stats.count += 1;
  stats.min = Math.min(stats.min, fontSizePt);
  stats.max = Math.max(stats.max, fontSizePt);
  if (fontSizePt < 10) stats.below10 += 1;
  if (fontSizePt < 12) stats.below12 += 1;
}

function collectFontStats(analysis, opts) {
  const stats = {
    count: 0,
    min: Infinity,
    max: 0,
    below10: 0,
    below12: 0,
    slideWidthPx: analysis.slideRect.width,
    slideHeightPx: analysis.slideRect.height,
    css20PxPt: textFontSizePt({ fontSize: 20 }, analysis.slideRect, opts.fontScale),
    css20PxPtAt96Dpi: cssPxToPtAt96Dpi(20) * opts.fontScale,
  };

  analysis.texts.forEach(item => updateFontStats(stats, textFontSizePt(item.style, analysis.slideRect, opts.fontScale)));
  analysis.tables.forEach(table => {
    table.rows.forEach(row => {
      row.cells.forEach(cell => {
        const textStyle = cell.textStyle || cell.style;
        updateFontStats(stats, textFontSizePt(textStyle, analysis.slideRect, opts.fontScale));
      });
    });
  });

  return stats;
}

// Reduce a slide's analysis into the decision manifest: one entry per element
// recording how it was routed (editable-text / native-shape / native-image /
// snapshot / background / table / skipped), its source locator, source-px and
// PPT-inch rects, and reason.
function buildSlideManifest(slideNo, analysis) {
  const srcRect = rect => ({
    left: Math.round(rect.left),
    top: Math.round(rect.top),
    width: Math.round(rect.width),
    height: Math.round(rect.height),
  });
  const pptRect = rect => {
    const p = toPptRect(rect, analysis.slideRect);
    return { x: round3(p.x), y: round3(p.y), w: round3(p.w), h: round3(p.h) };
  };
  const areaRatio = rect => round3(rectAreaRatio(rect, analysis.slideRect));
  const layer = el => ({
    order: Number.isFinite(Number(el.order)) ? Number(el.order) : 0,
    zOrder: Number.isFinite(Number(el.zOrder)) ? Number(el.zOrder) : 0,
    ...(el.zSource ? { zSource: el.zSource } : {}),
  });

  const elements = [];
  analysis.backgrounds.forEach(el => elements.push({
    kind: "background", decision: "background",
    source: el.source, locator: el.locator, reason: el.reason,
    rect: srcRect(el.rect), pptRect: pptRect(el.rect),
  }));
  analysis.snapshots.forEach(el => elements.push({
    kind: "snapshot", decision: "snapshot",
    source: el.source, locator: el.locator, reason: el.reason,
    areaRatio: Number.isFinite(el.areaRatio) ? round3(el.areaRatio) : areaRatio(el.rect),
    large: Boolean(el.large),
    allowLarge: Boolean(el.allowLarge),
    containsText: Boolean(el.containsText),
    layer: layer(el),
    rect: srcRect(el.rect), pptRect: pptRect(el.rect),
  }));
  (analysis.bypassedSnapshots || []).forEach(el => elements.push({
    kind: "snapshot-bypass", decision: "snapshot-bypassed",
    source: el.source, reason: el.reason,
    areaRatio: Number.isFinite(el.areaRatio) ? round3(el.areaRatio) : areaRatio(el.rect),
    rect: srcRect(el.rect), pptRect: pptRect(el.rect),
  }));
  (analysis.shapes || []).forEach(el => elements.push({
    kind: "shape", decision: "native-shape",
    source: el.source, locator: el.locator, reason: el.reason,
    shapeType: el.shapeType,
    line: el.shapeType === "line" ? {
      dashType: el.style && el.style.dashType ? el.style.dashType : "",
      beginArrowType: el.style && el.style.beginArrowType ? el.style.beginArrowType : "",
      endArrowType: el.style && el.style.endArrowType ? el.style.endArrowType : "",
    } : undefined,
    layer: layer(el),
    rect: srcRect(el.rect), pptRect: pptRect(el.rect),
  }));
  (analysis.images || []).forEach(el => elements.push({
    kind: "image", decision: "native-image",
    source: el.source, locator: el.locator, reason: el.reason,
    alt: el.alt,
    direct: Boolean(el.direct),
    sizingMode: el.sizingMode || "",
    naturalSize: el.naturalWidth && el.naturalHeight ? {
      width: el.naturalWidth,
      height: el.naturalHeight,
    } : undefined,
    layer: layer(el),
    rect: srcRect(el.rect), pptRect: pptRect(el.rect),
  }));
  (analysis.icons || []).forEach(el => elements.push({
    kind: "icon", decision: el.fallback ? "svg-fallback-image" : "native-icon",
    source: el.source, locator: el.locator, reason: el.reason,
    primitives: Array.isArray(el.primitives) ? el.primitives.length : 0,
    unsupported: el.unsupported || [],
    layer: layer(el),
    rect: srcRect(el.rect), pptRect: pptRect(el.rect),
  }));
  analysis.tables.forEach(table => elements.push({
    kind: "table", decision: "native-table",
    source: table.source, reason: "<table>",
    layer: layer(table),
    rect: srcRect(table.rect), pptRect: pptRect(table.rect),
    rows: table.rows.length,
    columns: table.gridColumnCount || table.colWidths.length,
    mergedCells: Boolean(table.hasMergedCells),
  }));
  (analysis.charts || []).forEach(chart => elements.push({
    kind: "chart", decision: chart.ok === false ? "chart-invalid" : "native-chart",
    source: chart.source, locator: chart.locator, reason: chart.ok === false ? chart.reason : "data-ppt-chart",
    layer: layer(chart),
    type: chart.kind || "",
    series: Array.isArray(chart.series) ? chart.series.length : 0,
    rect: srcRect(chart.rect), pptRect: pptRect(chart.rect),
  }));
  analysis.placeholders.forEach(item => elements.push({
    kind: "placeholder", decision: "placeholder",
    source: `placeholder#${item.id}`, reason: "data-ppt-placeholder",
    id: item.id,
    rect: srcRect(item.rect), pptRect: pptRect(item.rect),
  }));
  analysis.texts.forEach(item => elements.push({
    kind: "text", decision: "editable-text",
    source: item.source, locator: item.locator, reason: item.reason,
    layer: layer(item),
    text: item.text, rect: srcRect(item.rect), pptRect: pptRect(item.rect),
    chars: nonSpaceChars(item.text),
  }));
  analysis.skipped.forEach(item => elements.push({
    kind: "skipped", decision: "skipped",
    source: item.source, reason: item.reason,
    rect: srcRect(item.rect), pptRect: pptRect(item.rect),
  }));

  return {
    slide: slideNo,
    elements,
    raster: rasterStatsForAnalysis(analysis),
  };
}

function rectAreaRatio(rect, slideRect) {
  if (!rect || !slideRect) return 0;
  const slideArea = Math.max(1, slideRect.width * slideRect.height);
  return clamp((rect.width * rect.height) / slideArea, 0, 1);
}

function rasterStatsForAnalysis(analysis) {
  const snapshots = analysis.snapshots || [];
  const coverage = snapshots.reduce((total, item) => total + (Number.isFinite(item.areaRatio) ? item.areaRatio : rectAreaRatio(item.rect, analysis.slideRect)), 0);
  const maxCoverage = snapshots.reduce((max, item) => Math.max(max, Number.isFinite(item.areaRatio) ? item.areaRatio : rectAreaRatio(item.rect, analysis.slideRect)), 0);
  const largeSnapshots = snapshots.filter(item => (item.large || (Number.isFinite(item.areaRatio) && item.areaRatio >= 0.8)) && !item.allowLarge).length;
  const screenshotImages = (analysis.images || []).filter(item => !item.direct).length;
  const directImages = (analysis.images || []).filter(item => item.direct).length;
  return {
    snapshotCoverage: round3(coverage),
    maxSnapshotCoverage: round3(maxCoverage),
    largeSnapshots,
    snapshotModules: snapshots.length,
    bypassedSnapshots: (analysis.bypassedSnapshots || []).length,
    directImages,
    screenshotImages,
  };
}

function nativeSafetyFindings(slideNo, analysis, opts) {
  const warnings = [];
  const issues = [];
  const stats = rasterStatsForAnalysis(analysis);
  const textLift = analysis.totalVisibleChars > 0
    ? Math.min(1, analysis.editableChars / analysis.totalVisibleChars)
    : 1;

  const largeSnapshots = (analysis.snapshots || []).filter(item =>
    (item.large || (Number.isFinite(item.areaRatio) && item.areaRatio >= 0.8)) && !item.allowLarge
  );
  if (largeSnapshots.length > 0) {
    issues.push(
      `Slide ${slideNo}: ${largeSnapshots.length} snapshot module(s) cover >=80% of the slide. Add data-ppt-allow-large-snapshot/--allow-large-snapshots only for intentional raster modules.`
    );
  }
  if (opts.autoSnapshots) {
    warnings.push(`Slide ${slideNo}: --auto-snapshots is enabled; unmarked visuals may become pictures.`);
  }
  if (stats.snapshotModules >= 3 && (analysis.shapes || []).length === 0) {
    warnings.push(`Slide ${slideNo}: ${stats.snapshotModules} snapshot modules but 0 native shapes; check card/panel/divider markup.`);
  }
  if (opts.editableText && analysis.totalVisibleChars >= 20 && textLift < 0.85) {
    warnings.push(`Slide ${slideNo}: text lift is ${round3(textLift)}, below 0.85; text may be trapped in raster/SVG/canvas content.`);
  }
  return { issues, warnings, stats };
}

function escapeXml(value) {
  return String(value).replace(/[<>&"']/g, ch => ({
    "<": "&lt;", ">": "&gt;", "&": "&amp;", '"': "&quot;", "'": "&apos;",
  })[ch]);
}

// Render a color-coded bounding-box overlay over a slide and screenshot it, so
// authors can see which DOM element became which PPT layer. Captures the slide
// in its normal (text-visible) state; call before captureSlideImages.
async function renderDebugOverlay(page, slideIndex, analysis, diagnosticsDir) {
  const sr = analysis.slideRect;
  const colors = {
    "editable-text": "#16a34a",
    "native-shape": "#0891b2",
    "native-image": "#0d9488",
    "native-icon": "#65a30d",
    "svg-fallback-image": "#ca8a04",
    snapshot: "#ea580c",
    background: "#2563eb",
    "native-table": "#7c3aed",
    "native-chart": "#db2777",
    "chart-invalid": "#991b1b",
    skipped: "#dc2626",
  };
  const legend = [
    ["editable-text", "editable text"],
    ["native-shape", "native shape"],
    ["native-image", "native image"],
    ["native-icon", "native icon"],
    ["svg-fallback-image", "svg fallback"],
    ["snapshot", "snapshot module"],
    ["background", "background"],
    ["native-table", "native table"],
    ["native-chart", "native chart"],
    ["chart-invalid", "invalid chart"],
    ["skipped", "skipped (no-edit)"],
  ];

  const boxes = [];
  const pushBox = (rect, decision, source) => {
    if (!rect || rect.width < 2 || rect.height < 2) return;
    boxes.push({
      x: rect.left - sr.left,
      y: rect.top - sr.top,
      w: rect.width,
      h: rect.height,
      color: colors[decision] || "#6b7280",
      decision,
      source,
    });
  };
  analysis.backgrounds.forEach(el => pushBox(el.rect, "background", el.source));
  analysis.snapshots.forEach(el => pushBox(el.rect, "snapshot", el.source));
  (analysis.shapes || []).forEach(el => pushBox(el.rect, "native-shape", el.source));
  (analysis.images || []).forEach(el => pushBox(el.rect, "native-image", el.source));
  (analysis.icons || []).forEach(el => pushBox(el.rect, el.fallback ? "svg-fallback-image" : "native-icon", el.source));
  analysis.tables.forEach(el => pushBox(el.rect, "native-table", el.source));
  (analysis.charts || []).forEach(el => pushBox(el.rect, el.ok === false ? "chart-invalid" : "native-chart", el.source));
  analysis.texts.forEach(el => pushBox(el.rect, "editable-text", el.source));
  analysis.skipped.forEach(el => pushBox(el.rect, "skipped", el.source));

  const parts = [];
  parts.push(`<svg xmlns="http://www.w3.org/2000/svg" width="100%" height="100%" viewBox="0 0 ${round1(sr.width)} ${round1(sr.height)}" preserveAspectRatio="none" style="display:block;">`);
  parts.push(`<rect x="4" y="4" width="${round1(sr.width - 8)}" height="26" fill="rgba(255,255,255,0.85)" stroke="#94a3b8" stroke-width="1"/>`);
  let lx = 10;
  legend.forEach(([key, text]) => {
    parts.push(`<rect x="${lx}" y="12" width="12" height="12" fill="${colors[key]}" stroke="#0f172a" stroke-width="0.75"/>`);
    parts.push(`<text x="${lx + 16}" y="22" font-family="sans-serif" font-size="12" fill="#0f172a">${escapeXml(text)}</text>`);
    lx += 16 + text.length * 7 + 18;
  });
  boxes.forEach(box => {
    parts.push(`<rect x="${round1(box.x)}" y="${round1(box.y)}" width="${round1(box.w)}" height="${round1(box.h)}" fill="none" stroke="${box.color}" stroke-width="2"/>`);
    if (box.w > 70 && box.h > 16) {
      parts.push(`<text x="${round1(box.x + 4)}" y="${round1(box.y + 13)}" font-family="sans-serif" font-size="11" font-weight="600" fill="${box.color}">${escapeXml(box.decision)}</text>`);
    }
  });
  parts.push("</svg>");
  const svg = parts.join("");

  const overlayPath = path.join(diagnosticsDir, `overlay-slide-${String(slideIndex + 1).padStart(2, "0")}.png`);
  // Append the overlay INSIDE the slide element (not document.body). A descendant
  // is always captured by slide.screenshot(), and position:absolute; left:0/top:0
  // relative to the slide stays aligned regardless of page scroll.
  await page.evaluate(({ slideIndex, svg }) => {
    const slide = document.querySelector(`[data-pptx-slide-index="${slideIndex}"]`);
    if (!slide) return;
    if (slide.dataset.pptxPosBackup === undefined) {
      slide.dataset.pptxPosBackup = slide.style.position || "static";
    }
    if (window.getComputedStyle(slide).position === "static") {
      slide.style.position = "relative";
    }
    const holder = document.createElement("div");
    holder.setAttribute("data-pptx-overlay", "1");
    holder.style.cssText = "position:absolute;left:0;top:0;width:100%;height:100%;z-index:99999;pointer-events:none;";
    holder.innerHTML = svg;
    slide.appendChild(holder);
  }, { slideIndex, svg });

  try {
    await page.locator(`[data-pptx-slide-index="${slideIndex}"]`)
      .screenshot({ path: overlayPath, animations: "disabled" });
  } finally {
    await page.evaluate((slideIndex) => {
      document.querySelectorAll("[data-pptx-overlay='1']").forEach(el => el.remove());
      const slide = document.querySelector(`[data-pptx-slide-index="${slideIndex}"]`);
      if (slide && slide.dataset.pptxPosBackup !== undefined) {
        slide.style.position = slide.dataset.pptxPosBackup === "static" ? "" : slide.dataset.pptxPosBackup;
        delete slide.dataset.pptxPosBackup;
      }
    }, slideIndex);
  }
  return overlayPath;
}

async function loadRenderedHtml(page, input, opts) {
  await page.goto(input.url, { waitUntil: opts.waitUntil, timeout: 60000 });
  await page.evaluate(() => {
    if (document.fonts && document.fonts.ready) return document.fonts.ready.then(() => true);
    return true;
  });
  const imagesReady = await waitForPageAssets(page, opts.imageDecodeTimeoutMs);
  if (!imagesReady) {
    console.warn(`Warning: image decode wait timed out after ${opts.imageDecodeTimeoutMs}ms for ${input.label}; continuing with loaded assets.`);
  }
  if (opts.settleMs > 0) await page.waitForTimeout(opts.settleMs);
}

async function convert(providedOpts = null) {
  const opts = normalizeConvertOptions(providedOpts);
  const { chromium } = requirePlaywright();
  const outputPath = resolveUserPath(opts.out);
  const inputs = htmlInputsForOptions(opts);
  if (opts.strictAuthoring) runStaticAuthoringChecks(inputs);
  await applyTemplateSlideSize(opts.templatePptx);
  ensureDir(outputPath);
  const assetsDir = tempDirFor(outputPath);
  let diagnosticsDir = "";
  if (opts.debugOverlay) {
    const outDir = path.dirname(path.resolve(outputPath));
    const base = path.basename(outputPath, ".pptx");
    diagnosticsDir = path.join(outDir, `.${base}-diagnostics`);
    fs.rmSync(diagnosticsDir, { recursive: true, force: true });
    fs.mkdirSync(diagnosticsDir, { recursive: true });
  }
  const summary = {
    slideCount: 0,
    moduleCount: 0,
    shapeCount: 0,
    imageCount: 0,
    iconCount: 0,
    iconFallbackCount: 0,
    tableCount: 0,
    chartCount: 0,
    textCount: 0,
    placeholderCount: 0,
    bypassedSnapshotCount: 0,
    largeSnapshotCount: 0,
    maxSnapshotCoverage: 0,
    directImageCount: 0,
    screenshotImageCount: 0,
    nativeSafetyWarnings: [],
    editableText: opts.editableText,
    nativeTables: opts.nativeTables,
    fontCount: 0,
    minFontPt: Infinity,
    maxFontPt: 0,
    fontsBelow10: 0,
    fontsBelow12: 0,
  };
  const manifestSlides = [];
  let canvasSourcePx = null;
  let totalEditableChars = 0;
  let totalVisibleChars = 0;
  let totalExcludedChars = 0;
  let totalBakedChars = 0;

  console.log("HTML to PPTX converter");
  if (opts.slidesDir) {
    console.log(`Input:  ${resolveUserPath(opts.slidesDir)} (${inputs.length} HTML slide files)`);
  } else {
    console.log(`Input:  ${inputs[0].url}`);
  }
  console.log(`Output: ${outputPath}`);
  console.log(`Canvas: ${SLIDE_W_IN.toFixed(3)} x ${SLIDE_H_IN.toFixed(3)} in`);

  const browser = await launchBrowser(chromium, opts.browserChannel || "");

  try {
    const page = await browser.newPage({
      viewport: { width: opts.width, height: opts.height },
      // 1.5× 已足够投影/屏幕(~144ppi @ 10in)；2× 会产生 300+ppi 的整页截图，
      // 是"复制元素到其他 PPTX 后文件暴涨"的主要元凶。
      deviceScaleFactor: opts.screenshotScale,
    });
    await page.emulateMedia({ media: "screen" });

    const pres = new pptxgen();
    ensureStandardWideLayout(pres);
    pres.author = "ppt-design";
    pres.subject = "HTML rendered to PPTX";
    pres.title = opts.title || path.basename(outputPath, ".pptx");
    pres.lang = "zh-CN";
    pres.theme = {
      headFontFace: "Microsoft YaHei",
      bodyFontFace: "Microsoft YaHei",
      lang: "zh-CN",
    };

    let nextSlideIndex = 0;
    for (const input of inputs) {
      await loadRenderedHtml(page, input, opts);
      const inputSlideCount = await markSlides(page, opts.slideSelector, nextSlideIndex);
      console.log(`Slides from ${input.label}: ${inputSlideCount}`);
      const endSlideIndex = nextSlideIndex + inputSlideCount;

    for (let i = nextSlideIndex; i < endSlideIndex; i++) {
      const analysis = await analyzeSlide(page, i, opts);
      if (opts.strictAuthoring && analysis.strictErrors.length > 0) {
        throw new Error(
          `Strict authoring validation failed on slide ${i + 1}:\n` +
          analysis.strictErrors.map((error, idx) => `  ${idx + 1}. ${error}`).join("\n")
        );
      }
      const safety = nativeSafetyFindings(i + 1, analysis, opts);
      if (opts.nativeSafety && safety.issues.length > 0) {
        throw new Error(
          "Native-object safety failed:\n" +
          safety.issues.map((issue, idx) => `  ${idx + 1}. ${issue}`).join("\n")
        );
      }
      summary.largeSnapshotCount += safety.stats.largeSnapshots;
      summary.maxSnapshotCoverage = Math.max(summary.maxSnapshotCoverage, safety.stats.maxSnapshotCoverage);
      summary.bypassedSnapshotCount += safety.stats.bypassedSnapshots;
      summary.directImageCount += safety.stats.directImages;
      summary.screenshotImageCount += safety.stats.screenshotImages;
      if (safety.warnings.length > 0) summary.nativeSafetyWarnings.push(...safety.warnings);
      if (opts.debugOverlay) {
        await renderDebugOverlay(page, i, analysis, diagnosticsDir);
      }
      const fontStats = collectFontStats(analysis, opts);
      const images = await captureSlideImages(page, i, analysis, assetsDir, opts);
      summary.moduleCount += images.modules.length;
      summary.shapeCount += (analysis.shapes || []).length;
      summary.imageCount += images.pictures.length;
      summary.iconCount += (analysis.icons || []).filter(item => !item.fallback).length;
      summary.iconFallbackCount += images.iconFallbacks.length;
      summary.tableCount += analysis.tables.length;
      summary.chartCount += (analysis.charts || []).filter(item => item.ok !== false).length;
      summary.textCount += analysis.texts.length;
      summary.placeholderCount += analysis.placeholders.length;
      summary.fontCount += fontStats.count;
      summary.minFontPt = Math.min(summary.minFontPt, fontStats.min);
      summary.maxFontPt = Math.max(summary.maxFontPt, fontStats.max);
      summary.fontsBelow10 += fontStats.below10;
      summary.fontsBelow12 += fontStats.below12;

      // Decision manifest + editability (text-lift) metric for this slide.
      // totalVisibleChars already excludes [data-ppt-no-edit]/aria-hidden text
      // (countChars(slide,false)), so it IS the denominator; excludedChars is
      // reported separately as informational skippedChars, not subtracted again.
      const slideEditableChars = analysis.editableChars;
      const slideDenominator = analysis.totalVisibleChars;
      const slideBakedChars = Math.max(0, slideDenominator - slideEditableChars);
      const slideLift = slideDenominator > 0 ? Math.min(1, slideEditableChars / slideDenominator) : 1;
      totalEditableChars += slideEditableChars;
      totalVisibleChars += analysis.totalVisibleChars;
      totalExcludedChars += analysis.excludedChars;
      totalBakedChars += slideBakedChars;
      if (!canvasSourcePx) {
        canvasSourcePx = {
          width: round1(analysis.slideRect.width),
          height: round1(analysis.slideRect.height),
        };
      }
      manifestSlides.push({
        ...buildSlideManifest(i + 1, analysis),
        chars: {
          editable: slideEditableChars,
          baked: slideBakedChars,
          skipped: analysis.excludedChars,
          visible: analysis.totalVisibleChars,
          lift: round3(slideLift),
        },
      });
      const pptSlide = pres.addSlide();
      pptSlide.background = {
        color: analysis.slideBackgroundColor ? normalizeColor(analysis.slideBackgroundColor) : "FFFFFF",
      };

      images.backgrounds.forEach(background => {
        const rect = toPptRect(background.rect, analysis.slideRect);
        pptSlide.addImage({
          path: background.path,
          x: rect.x,
          y: rect.y,
          w: rect.w,
          h: rect.h,
        });
      });

      const orderedVisuals = [
        ...(analysis.shapes || []).map(item => ({ type: "shape", order: item.order, item })),
        ...(analysis.icons || []).filter(item => !item.fallback).map(item => ({ type: "icon", order: item.order, item })),
        ...images.pictures.map(item => ({ type: "picture", order: item.order, item })),
        ...images.iconFallbacks.map(item => ({ type: "picture", order: item.order, item })),
        ...images.modules.map(item => ({ type: "snapshot", order: item.order, item })),
        ...(opts.nativeTables ? analysis.tables.map(item => ({ type: "table", order: item.order, item })) : []),
        ...(analysis.charts || []).filter(item => item.ok !== false).map(item => ({ type: "chart", order: item.order, item })),
        ...(opts.editableText ? analysis.texts.map(item => ({ type: "text", order: item.order, item })) : []),
      ].sort((a, b) => {
        const zA = Number.isFinite(Number(a.item && a.item.zOrder)) ? Number(a.item.zOrder) : 0;
        const zB = Number.isFinite(Number(b.item && b.item.zOrder)) ? Number(b.item.zOrder) : 0;
        return zA - zB || (a.order || 0) - (b.order || 0);
      });

      orderedVisuals.forEach(visual => {
        if (visual.type === "shape") {
          addNativeShape(pptSlide, pres, visual.item, analysis.slideRect);
        } else if (visual.type === "icon") {
          addNativeIcon(pptSlide, pres, visual.item, analysis.slideRect);
        } else if (visual.type === "picture") {
          addNativePicture(pptSlide, visual.item, analysis.slideRect);
        } else if (visual.type === "table") {
          addNativeTable(pptSlide, visual.item, analysis.slideRect, opts);
        } else if (visual.type === "chart") {
          addNativeChart(pptSlide, pres, visual.item, analysis.slideRect, opts);
        } else if (visual.type === "text") {
          addTextOverlay(pptSlide, visual.item, analysis.slideRect, opts);
        } else {
          const rect = toPptRect(visual.item.rect, analysis.slideRect);
          pptSlide.addImage({
            path: visual.item.path,
            x: rect.x,
            y: rect.y,
            w: rect.w,
            h: rect.h,
          });
        }
      });

      console.log(
        `  [${String(i + 1).padStart(2, "0")}] backgrounds=${images.backgrounds.length} shapes=${(analysis.shapes || []).length} icons=${(analysis.icons || []).filter(item => !item.fallback).length} iconFallbacks=${images.iconFallbacks.length} images=${images.pictures.length} modules=${images.modules.length} bypassed=${(analysis.bypassedSnapshots || []).length} tables=${analysis.tables.length} charts=${(analysis.charts || []).filter(item => item.ok !== false).length} text=${analysis.texts.length} placeholders=${analysis.placeholders.length}`
      );
      safety.warnings.forEach(warning => console.warn(`       warning: ${warning}`));
      if (analysis.placeholders.length > 0) {
        analysis.placeholders.forEach(placeholder => {
          const rect = toPptRect(placeholder.rect, analysis.slideRect);
          console.log(
            `       placeholder ${placeholder.id}: x=${rect.x.toFixed(2)} y=${rect.y.toFixed(2)} w=${rect.w.toFixed(2)} h=${rect.h.toFixed(2)}`
          );
        });
      }
      if (fontStats.count > 0) {
        console.log(
          `       fonts=${fontStats.min.toFixed(1)}-${fontStats.max.toFixed(1)}pt; css20px=${fontStats.css20PxPt.toFixed(1)}pt at ${Math.round(fontStats.slideWidthPx)}x${Math.round(fontStats.slideHeightPx)}px`
        );
      }
    }
      nextSlideIndex = endSlideIndex;
    }
    summary.slideCount = nextSlideIndex;
    console.log(`Slides: ${summary.slideCount}`);

    await pres.writeFile({ fileName: outputPath });
    await patchPptxTextBehavior(outputPath);

    // Write the decision manifest beside the PPTX (always). It records how every
    // element was routed and carries the text-lift editability metric.
    const deckDenominator = totalVisibleChars;
    const textLiftRatio = deckDenominator > 0 ? Math.min(1, totalEditableChars / deckDenominator) : 1;
    const byDecision = manifestSlides.reduce((acc, slide) => {
      slide.elements.forEach(el => { acc[el.decision] = (acc[el.decision] || 0) + 1; });
      return acc;
    }, {});
    const elementCount = manifestSlides.reduce((n, slide) => n + slide.elements.length, 0);
    const manifest = {
      tool: "html-to-pptx",
      source: opts.slidesDir || opts.html,
      inputs: inputs.map(input => input.filePath || input.label),
      canvas: {
        sourcePx: canvasSourcePx || { width: opts.width, height: opts.height },
        pptxIn: { width: round3(SLIDE_W_IN), height: round3(SLIDE_H_IN) },
      },
      generatedAt: new Date().toISOString(),
      summary: {
        slideCount: summary.slideCount,
        elementCount,
        byDecision,
        nativeShapes: summary.shapeCount,
        nativeImages: summary.imageCount,
        nativeIcons: summary.iconCount,
        iconFallbacks: summary.iconFallbackCount,
        snapshotModules: summary.moduleCount,
        bypassedSnapshots: summary.bypassedSnapshotCount,
        largeSnapshots: summary.largeSnapshotCount,
        maxSnapshotCoverage: round3(summary.maxSnapshotCoverage),
        nativeTables: summary.tableCount,
        nativeCharts: summary.chartCount,
        invalidCharts: byDecision["chart-invalid"] || 0,
        directImages: summary.directImageCount,
        screenshotImages: summary.screenshotImageCount,
        nativeSafetyWarnings: summary.nativeSafetyWarnings,
        editableChars: totalEditableChars,
        bakedChars: totalBakedChars,
        skippedChars: totalExcludedChars,
        totalChars: totalVisibleChars,
        textLiftRatio: round3(textLiftRatio),
      },
      slides: manifestSlides,
    };
    const manifestPath = path.join(
      path.dirname(outputPath),
      `${path.basename(outputPath, ".pptx")}.manifest.json`
    );
    fs.writeFileSync(manifestPath, JSON.stringify(manifest, null, 2));
    console.log(`Manifest: ${manifestPath}`);
    console.log(`Text lift: ${round3(textLiftRatio)} (${totalEditableChars}/${deckDenominator} editable chars)`);
    if (opts.validate) {
      const validation = await validatePptx(outputPath, summary);
      console.log(
        `Validated: slides=${validation.slideCount} text=${validation.textCount} tables=${validation.tableCount} noAutofit=${validation.noAutofitCount}`
      );
    }
    if (!opts.keepAssets) {
      fs.rmSync(assetsDir, { recursive: true, force: true });
    } else {
      console.log(`Assets: ${assetsDir}`);
    }
    if (diagnosticsDir) {
      console.log(`Diagnostics: ${diagnosticsDir}`);
    }
    if (summary.fontCount > 0) {
      console.log(`Font range: ${summary.minFontPt.toFixed(1)}-${summary.maxFontPt.toFixed(1)}pt`);
      if (summary.fontsBelow10 > 0) {
        console.warn(
          `Warning: ${summary.fontsBelow10} text/table runs exported below 10pt. For PPT copy compatibility, enlarge the HTML font sizes or export with a matching --template-pptx / --font-scale.`
        );
      } else if (summary.fontsBelow12 > 0) {
        console.warn(
          `Warning: ${summary.fontsBelow12} text/table runs exported below 12pt. Body text may look small when copied into other decks.`
        );
      }
    }
    if (summary.placeholderCount > 0) {
      console.log(`Placeholders: ${summary.placeholderCount}`);
    }
    if (summary.chartCount > 0) {
      console.log(`Native charts: ${summary.chartCount}`);
    }
    const stats = fs.statSync(outputPath);
    console.log(`Done: ${(stats.size / 1024).toFixed(1)} KB`);
    return {
      ...summary,
      outputPath,
      manifestPath,
      textLiftRatio: round3(textLiftRatio),
      assetsDir: opts.keepAssets ? assetsDir : "",
      diagnosticsDir,
      fileSize: stats.size,
      minFontPt: summary.minFontPt === Infinity ? 0 : summary.minFontPt,
    };
  } catch (err) {
    if (!opts.keepAssets) {
      fs.rmSync(assetsDir, { recursive: true, force: true });
      if (diagnosticsDir) fs.rmSync(diagnosticsDir, { recursive: true, force: true });
      console.error("Temporary screenshot assets cleaned after failure. Re-run with --keep-assets for diagnosis.");
    }
    throw err;
  } finally {
    await browser.close();
  }
}

if (require.main === module) {
  convert().catch((err) => {
    console.error(`Error: ${err.message}`);
    process.exit(1);
  });
} else {
  module.exports = {
    convert,
    convertHtmlToPptx: convert,
    defaultOptions,
  };
}
