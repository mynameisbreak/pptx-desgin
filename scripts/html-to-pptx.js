#!/usr/bin/env node

/**
 * Convert rendered HTML slides to PPTX.
 *
 * Rendering strategy:
 * 1. Use Playwright to render the real HTML/CSS/images/icons.
 * 2. Capture each marked module/div as a PNG visual layer.
 * 3. Hide rendered text in screenshots.
 * 4. Add editable PPT text boxes at the same positions with computed styles.
 *
 * Markup conventions:
 * - Slide containers: [data-slide], .slide, .ppt-slide, section
 * - Snapshot modules: [data-ppt-snapshot], [data-ppt-component],
 *   [data-ppt-module], .ppt-snapshot, .ppt-component, .ppt-module
 * - Optional background-only layers: [data-ppt-background],
 *   .ppt-background, .slide-bg, .background-layer
 * - Force editable text: [data-ppt-text]
 * - Exclude editable text: [data-ppt-no-edit]
 */

const fs = require("fs");
const path = require("path");
const { pathToFileURL } = require("url");
const pptxgen = require("pptxgenjs");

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
  ".card",
  ".kpi-card",
  ".metric-card",
  ".chart-card",
  ".visual-card",
  ".content-card",
  ".image-card",
  ".title-bar",
  ".foot-note",
  ".panel",
  ".region-panel",
  ".region-group",
  ".compact-notes",
  ".summary-grid",
  ".focus-list",
  ".warn-box",
  ".insight-box",
  ".main-kpi",
  "img",
  "svg",
  "canvas",
  "[role='img']",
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

Options:
  --slide-selector <css>      Slide selector. Default: ${DEFAULT_SLIDE_SELECTOR}
  --snapshot-selector <css>   Module/div screenshot selector.
  --background-selector <css> Optional background-only screenshot selector.
  --text-selector <css>       Editable text selector.
  --width <px>                Browser viewport width. Default: 1280
  --height <px>               Browser viewport height. Default: 720
  --settle <ms>               Wait after loading. Default: 300
  --browser-channel <name>    Playwright channel, e.g. chrome or msedge.
  --template-pptx <path>      Match output slide size to an existing PPTX.
  --title <title>             PPTX document title.
  --font-scale <number>       Scale editable text font sizes. Default: 1
  --force-font-face <name>    Override all editable PPT text/table fonts.
  --text-width-buffer <ratio> Expand editable text boxes horizontally. Default: 0.35
  --text-x-nudge <px>         Shift editable text horizontally in source pixels. Default: 0
  --text-y-nudge <px>         Shift editable text vertically in source pixels. Default: 0
  --no-module-screenshots     Use one full-slide screenshot layer only.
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
    } else if (key === "--out" && next) {
      opts.out = next;
      i++;
    } else if (key === "--slide-selector" && next) {
      opts.slideSelector = next;
      i++;
    } else if (key === "--snapshot-selector" && next) {
      opts.snapshotSelector = next;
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
    } else if (key === "--no-module-screenshots") {
      opts.moduleScreenshots = false;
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
    out: "./output/html-export.pptx",
    slideSelector: DEFAULT_SLIDE_SELECTOR,
    snapshotSelector: DEFAULT_SNAPSHOT_SELECTOR,
    backgroundSelector: DEFAULT_BACKGROUND_SELECTOR,
    textSelector: DEFAULT_TEXT_SELECTOR,
    width: 1280,
    height: 720,
    settleMs: 300,
    browserChannel: "",
    templatePptx: "",
    title: "",
    fontScale: 1,
    forceFontFace: "",
    textWidthBuffer: 0.35,
    textXNudge: 0,
    textYNudge: 0,
    moduleScreenshots: true,
    nativeTables: true,
    editableText: true,
    strictAuthoring: false,
    keepAssets: false,
    debugOverlay: false,
    validate: true,
  };
}

function validateOptions(opts, printUsage = false) {
  if (!opts.html) {
    if (printUsage) usage();
    throw new Error("Missing required --html argument.");
  }
  if (!Number.isFinite(opts.width) || opts.width <= 0) opts.width = 1280;
  if (!Number.isFinite(opts.height) || opts.height <= 0) opts.height = 720;
  if (!Number.isFinite(opts.settleMs) || opts.settleMs < 0) opts.settleMs = 300;
  if (!Number.isFinite(opts.fontScale) || opts.fontScale <= 0) opts.fontScale = 1;
  opts.forceFontFace = String(opts.forceFontFace || "").trim();
  if (!Number.isFinite(opts.textWidthBuffer) || opts.textWidthBuffer < 0) opts.textWidthBuffer = 0.35;
  if (!Number.isFinite(opts.textXNudge)) opts.textXNudge = 0;
  if (!Number.isFinite(opts.textYNudge)) opts.textYNudge = 0;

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

async function markSlides(page, slideSelector) {
  const count = await page.evaluate((selector) => {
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
      slide.setAttribute("data-pptx-slide-index", String(index));
    });

    return slides.length;
  }, slideSelector);

  return count;
}

async function analyzeSlide(page, index, opts) {
  return page.evaluate(({ index, snapshotSelector, backgroundSelector, textSelector, moduleScreenshots, editableText, nativeTables, strictAuthoring }) => {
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

      return errors;
    }

    function tableInfo(tableEl, tableIndex) {
      tableEl.setAttribute("data-pptx-native-table", `${index}-${tableIndex}`);
      const rows = Array.from(tableEl.rows).filter(row => visible(row));
      const firstRowCells = rows[0] ? Array.from(rows[0].cells) : [];
      const tableRect = rectFor(tableEl);
      const colWidths = firstRowCells.map(cell => rectFor(cell).width);
      const rowHeights = rows.map(row => rectFor(row).height);

      function dominantTextElement(cell) {
        const cellText = textValue(cell);
        if (!cellText) return null;
        const candidates = Array.from(cell.querySelectorAll("*"))
          .filter(el => visible(el) && hasText(el));
        return candidates.find(el => textValue(el) === cellText) || null;
      }

      return {
        index: tableIndex,
        source: descriptorFor(tableEl),
        rect: tableRect,
        colWidths,
        rowHeights,
        rows: rows.map(row => ({
          cells: Array.from(row.cells).map(cell => ({
            text: applyTextTransform(textValue(cell), styleFor(dominantTextElement(cell) || cell).textTransform),
            rect: rectFor(cell),
            isHeader: cell.tagName.toUpperCase() === "TH",
            colSpan: cell.colSpan || 1,
            rowSpan: cell.rowSpan || 1,
            style: styleFor(cell),
            textStyle: styleFor(dominantTextElement(cell) || cell),
          })),
        })),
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

    const slideRect = rectFor(slide);
    const slideStyle = window.getComputedStyle(slide);
    const slideBackgroundColor = solidColor(slideStyle.backgroundColor);
    const strictErrors = strictErrorsFor(slide, slideRect);
    const tables = nativeTables
      ? Array.from(slide.querySelectorAll("table")).filter(el => visible(el)).map(tableInfo)
      : [];
    const placeholders = Array.from(slide.querySelectorAll(".placeholder, [data-ppt-placeholder]"))
      .filter(el => visible(el))
      .map((el, placeholderIndex) => ({
        id: el.id || el.getAttribute("data-ppt-placeholder") || `placeholder-${placeholderIndex + 1}`,
        rect: rectFor(el),
      }));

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
    if (moduleScreenshots && snapshotSelector) {
      const explicit = Array.from(slide.querySelectorAll(snapshotSelector))
        .filter(el => visible(el) && el !== slide && (!nativeTables || !el.closest("table")))
        .filter(el => !backgroundEls.some(bg => bg === el || bg.contains(el)));
      const autoSelector = nativeTables
        ? "div, section, article, aside, header, footer, figure, img, svg, canvas, video, [role='img']"
        : "div, section, article, aside, header, footer, figure, table, img, svg, canvas, video, [role='img']";
      const automatic = Array.from(slide.querySelectorAll(autoSelector))
        .filter(el => visible(el) && isAutoSnapshotCandidate(el))
        .filter(el => !backgroundEls.some(bg => bg === el || bg.contains(el)));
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
      .filter(el => visible(el) && el !== slide);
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
        return {
          index: shotIndex,
          source: descriptorFor(el),
          locator: `data-pptx-shot-index="${index}-${shotIndex}"`,
          rect: rectFor(el),
          reason: isExplicit ? "snapshot selector" : "auto visual surface",
        };
      }),
      tables,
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
    backgroundSelector: opts.backgroundSelector,
    textSelector: opts.textSelector,
    moduleScreenshots: opts.moduleScreenshots,
    editableText: opts.editableText,
    nativeTables: opts.nativeTables,
    strictAuthoring: opts.strictAuthoring,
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
  await prepareSlideForScreenshots(page, slideIndex, opts);

  // 背景图 flatten 到 slide 背景色：视觉上等价于原来的透明叠加(背景本就压在该色之上)。
  const bgHex = "#" + (analysis.slideBackgroundColor ? normalizeColor(analysis.slideBackgroundColor) : "ffffff");

  const backgrounds = [];
  if (!opts.moduleScreenshots) {
    const slideLocator = page.locator(`[data-pptx-slide-index="${slideIndex}"]`);
    const fullSlidePath = path.join(assetsDir, `slide_${String(slideIndex + 1).padStart(2, "0")}_full.png`);
    await slideLocator.screenshot({ path: fullSlidePath, animations: "disabled" });
    const optimized = await optimizeScreenshot(fullSlidePath, { bgHex, asJpeg: true });
    backgrounds.push({ path: optimized, rect: analysis.slideRect });
    return { backgrounds, modules: [] };
  }

  for (const background of analysis.backgrounds) {
    const backgroundPath = path.join(
      assetsDir,
      `slide_${String(slideIndex + 1).padStart(2, "0")}_background_${String(background.index + 1).padStart(2, "0")}.png`
    );
    await page.locator(`[data-pptx-background-index="${slideIndex}-${background.index}"]`)
      .screenshot({ path: backgroundPath, animations: "disabled" });
    const optimized = await optimizeScreenshot(backgroundPath, { bgHex, asJpeg: true });
    backgrounds.push({ path: optimized, rect: background.rect });
  }

  const modules = [];
  for (const snapshot of analysis.snapshots) {
    const modulePath = path.join(
      assetsDir,
      `slide_${String(slideIndex + 1).padStart(2, "0")}_module_${String(snapshot.index + 1).padStart(2, "0")}.png`
    );
    await screenshotSnapshotLayer(page, slideIndex, snapshot.index, modulePath);
    const optimized = await optimizeScreenshot(modulePath, { bgHex, asJpeg: false });
    modules.push({ path: optimized, rect: snapshot.rect });
  }

  return { backgrounds, modules };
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
// recording how it was routed (editable-text / snapshot / background / table /
// skipped), its source locator, source-px and PPT-inch rects, and reason.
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

  const elements = [];
  analysis.backgrounds.forEach(el => elements.push({
    kind: "background", decision: "background",
    source: el.source, locator: el.locator, reason: el.reason,
    rect: srcRect(el.rect), pptRect: pptRect(el.rect),
  }));
  analysis.snapshots.forEach(el => elements.push({
    kind: "snapshot", decision: "snapshot",
    source: el.source, locator: el.locator, reason: el.reason,
    rect: srcRect(el.rect), pptRect: pptRect(el.rect),
  }));
  analysis.tables.forEach(table => elements.push({
    kind: "table", decision: "native-table",
    source: table.source, reason: "<table>",
    rect: srcRect(table.rect), pptRect: pptRect(table.rect),
    rows: table.rows.length,
  }));
  analysis.texts.forEach(item => elements.push({
    kind: "text", decision: "editable-text",
    source: item.source, locator: item.locator, reason: item.reason,
    text: item.text, rect: srcRect(item.rect), pptRect: pptRect(item.rect),
    chars: nonSpaceChars(item.text),
  }));
  analysis.skipped.forEach(item => elements.push({
    kind: "skipped", decision: "skipped",
    source: item.source, reason: item.reason,
    rect: srcRect(item.rect), pptRect: pptRect(item.rect),
  }));

  return { slide: slideNo, elements };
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
    snapshot: "#ea580c",
    background: "#2563eb",
    "native-table": "#7c3aed",
    skipped: "#dc2626",
  };
  const legend = [
    ["editable-text", "editable text"],
    ["snapshot", "snapshot module"],
    ["background", "background"],
    ["native-table", "native table"],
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
  analysis.tables.forEach(el => pushBox(el.rect, "native-table", el.source));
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

async function convert(providedOpts = null) {
  const opts = normalizeConvertOptions(providedOpts);
  const { chromium } = requirePlaywright();
  const outputPath = resolveUserPath(opts.out);
  const inputUrl = inputToUrl(opts.html);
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
    tableCount: 0,
    textCount: 0,
    placeholderCount: 0,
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
  console.log(`Input:  ${inputUrl}`);
  console.log(`Output: ${outputPath}`);
  console.log(`Canvas: ${SLIDE_W_IN.toFixed(3)} x ${SLIDE_H_IN.toFixed(3)} in`);

  const browser = await launchBrowser(chromium, opts.browserChannel || "");

  try {
    const page = await browser.newPage({
      viewport: { width: opts.width, height: opts.height },
      // 1.5× 已足够投影/屏幕(~144ppi @ 10in)；2× 会产生 300+ppi 的整页截图，
      // 是"复制元素到其他 PPTX 后文件暴涨"的主要元凶。
      deviceScaleFactor: 1.5,
    });
    await page.emulateMedia({ media: "screen" });
    await page.goto(inputUrl, { waitUntil: "networkidle", timeout: 60000 });
    await page.evaluate(() => {
      if (document.fonts && document.fonts.ready) return document.fonts.ready.then(() => true);
      return true;
    });
    if (opts.settleMs > 0) await page.waitForTimeout(opts.settleMs);

    const slideCount = await markSlides(page, opts.slideSelector);
    summary.slideCount = slideCount;
    console.log(`Slides: ${slideCount}`);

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

    for (let i = 0; i < slideCount; i++) {
      const analysis = await analyzeSlide(page, i, opts);
      if (opts.strictAuthoring && analysis.strictErrors.length > 0) {
        throw new Error(
          `Strict authoring validation failed on slide ${i + 1}:\n` +
          analysis.strictErrors.map((error, idx) => `  ${idx + 1}. ${error}`).join("\n")
        );
      }
      if (opts.debugOverlay) {
        await renderDebugOverlay(page, i, analysis, diagnosticsDir);
      }
      const fontStats = collectFontStats(analysis, opts);
      const images = await captureSlideImages(page, i, analysis, assetsDir, opts);
      summary.moduleCount += images.modules.length;
      summary.tableCount += analysis.tables.length;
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

      images.modules.forEach(module => {
        const rect = toPptRect(module.rect, analysis.slideRect);
        pptSlide.addImage({
          path: module.path,
          x: rect.x,
          y: rect.y,
          w: rect.w,
          h: rect.h,
        });
      });

      if (opts.nativeTables) {
        analysis.tables.forEach(table => addNativeTable(pptSlide, table, analysis.slideRect, opts));
      }

      if (opts.editableText) {
        analysis.texts.forEach(item => addTextOverlay(pptSlide, item, analysis.slideRect, opts));
      }

      console.log(
        `  [${String(i + 1).padStart(2, "0")}] backgrounds=${images.backgrounds.length} modules=${images.modules.length} tables=${analysis.tables.length} text=${analysis.texts.length} placeholders=${analysis.placeholders.length}`
      );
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
      source: opts.html,
      canvas: {
        sourcePx: canvasSourcePx || { width: opts.width, height: opts.height },
        pptxIn: { width: round3(SLIDE_W_IN), height: round3(SLIDE_H_IN) },
      },
      generatedAt: new Date().toISOString(),
      summary: {
        slideCount,
        elementCount,
        byDecision,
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
