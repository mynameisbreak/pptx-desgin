const fs = require("fs");
const path = require("path");

function attrValue(attrs, name) {
  const match = String(attrs || "").match(new RegExp(`${name}\\s*=\\s*["']([^"']*)["']`, "i"));
  return match ? match[1] : "";
}

function hasAttr(attrs, name) {
  return new RegExp(`\\b${name}(?:\\s*=|\\b)`, "i").test(String(attrs || ""));
}

function descriptor(tag, attrs) {
  const id = attrValue(attrs, "id");
  const cls = attrValue(attrs, "class").trim().replace(/\s+/g, ".");
  return `${tag}${id ? `#${id}` : ""}${cls ? `.${cls}` : ""}`;
}

function stripComments(html) {
  return String(html || "").replace(/<!--[\s\S]*?-->/g, "");
}

function styleBlocks(html) {
  const blocks = [];
  const re = /<style\b[^>]*>([\s\S]*?)<\/style>/gi;
  let match;
  while ((match = re.exec(html))) blocks.push(match[1] || "");
  return blocks;
}

function linkedStyleBlocks(html, file, warnings) {
  if (!file) return [];
  const blocks = [];
  const linkRe = /<link\b([^>]*)>/gi;
  let match;
  while ((match = linkRe.exec(html))) {
    const attrs = match[1] || "";
    const rel = attrValue(attrs, "rel").toLowerCase();
    const href = attrValue(attrs, "href");
    if (!/\bstylesheet\b/.test(rel) || !href) continue;
    if (/^(?:https?:)?\/\//i.test(href)) {
      warnings.push(`External stylesheet "${href}" is not self-contained; use local CSS for PPTX-bound HTML.`);
      continue;
    }
    if (/^(?:data|javascript):/i.test(href) || href.startsWith("#")) continue;
    let decoded = href.split(/[?#]/)[0];
    try { decoded = decodeURI(decoded); } catch (_) { /* keep raw href */ }
    const cssPath = path.resolve(path.dirname(file), decoded);
    if (!fs.existsSync(cssPath) || !fs.statSync(cssPath).isFile()) {
      warnings.push(`Stylesheet not found: ${href}`);
      continue;
    }
    blocks.push(fs.readFileSync(cssPath, "utf8"));
  }
  return blocks;
}

function splitCssList(value) {
  const parts = [];
  let start = 0;
  let depth = 0;
  for (let i = 0; i < value.length; i++) {
    const ch = value[i];
    if (ch === "(") depth += 1;
    else if (ch === ")") depth = Math.max(0, depth - 1);
    else if (ch === "," && depth === 0) {
      parts.push(value.slice(start, i).trim());
      start = i + 1;
    }
  }
  parts.push(value.slice(start).trim());
  return parts.filter(Boolean);
}

function styleOf(attrs) {
  return attrValue(attrs, "style").toLowerCase();
}

function isSnapshotIntent(attrs) {
  return hasAttr(attrs, "data-ppt-force-snapshot") ||
    hasAttr(attrs, "data-ppt-snapshot") ||
    hasAttr(attrs, "data-ppt-component") ||
    hasAttr(attrs, "data-ppt-module") ||
    hasAttr(attrs, "data-ppt-background");
}

function attrPairs(attrs, names) {
  return names
    .filter(name => hasAttr(attrs, name))
    .map(name => ({ name, value: attrValue(attrs, name) }));
}

function hasExplicitSnapshotContract(html) {
  return /<[^>]+\b(?:data-ppt-force-snapshot|data-ppt-snapshot|data-ppt-component|data-ppt-module|data-ppt-background)(?:\s*=|\b)/i
    .test(String(html || ""));
}

function checkCss(cssInput, warnings, context = {}) {
  const css = String(cssInput || "").toLowerCase();
  if (!css) return;
  const hasSnapshot = Boolean(context.hasSnapshot);

  if (/\b(?:font-size|width|height|left|top|right|bottom|margin|padding)\s*:[^;{}]*(?:vw|vh|vmin|vmax)\b/.test(css)) {
    warnings.push("CSS uses viewport units in sizing/positioning; use fixed px geometry on a 1280x720 canvas.");
  }
  if (/\bzoom\s*:/.test(css)) {
    warnings.push("CSS uses zoom; use explicit px sizing so editable PPT text and shapes stay aligned.");
  }
  if (/\bposition\s*:\s*(?:fixed|sticky)\b/.test(css)) {
    warnings.push("CSS uses fixed/sticky positioning; use absolute/static geometry inside the slide.");
  }
  if (/\btransform\s*:[^;{}]*(?:scale|skew)\s*\(/.test(css)) {
    warnings.push("CSS uses transform scale/skew; PPTX supports simple rotate best, so scale/skew can misalign editable overlays.");
  }
  if (/\b(?:mix-blend-mode\s*:\s*(?!normal\b)|isolation\s*:\s*isolate|transform-style\s*:\s*preserve-3d|perspective\s*:)/.test(css)) {
    warnings.push("CSS creates a complex stacking/blending context; use simple sibling layers and numeric data-ppt-layer.");
  }
  if (/\b(?:background|background-image)\s*:[^;{}]*url\s*\(/.test(css)) {
    if (!hasSnapshot) warnings.push("CSS background images detected; use real <img> elements or explicit data-ppt-background.");
  }
  if (/\b(?:linear-gradient|radial-gradient|conic-gradient)\s*\(/.test(css)) {
    if (!hasSnapshot) warnings.push("CSS gradients detected; use flat fills, a supported native chart/shape contract, or an explicit snapshot exception.");
  }
  if (/\b(?:filter|backdrop-filter|clip-path|mask|mask-image|-webkit-mask|-webkit-box-reflect|box-reflect)\s*:/.test(css)) {
    if (!hasSnapshot) warnings.push("CSS filter/mask/clip-path/reflection detected; simplify or mark an explicit snapshot exception.");
  }
  if (/(^|[^\w-])(?:animation|transition)(?:-[\w-]+)?\s*:|@keyframes\b/.test(css)) {
    warnings.push("CSS animation/transition detected; PPTX export is static.");
  }
  if (/::(?:before|after)\b/.test(css)) {
    warnings.push("CSS pseudo-element visuals detected; create real DOM elements for PPTX-bound shapes/icons/text.");
  }

  (css.match(/\bz-index\s*:[^;{}]+/g) || []).forEach(rule => {
    const value = rule.split(":").slice(1).join(":").trim();
    if (!/^(?:auto|inherit|initial|unset|-?\d+)$/i.test(value)) {
      warnings.push(`CSS z-index "${value}" is not numeric; use data-ppt-layer for deterministic PPT layer order.`);
    }
  });
  (css.match(/\bbox-shadow\s*:[^;{}]+/g) || []).forEach(rule => {
    const value = rule.split(":").slice(1).join(":");
    if (/\binset\b/.test(value) || splitCssList(value).length > 1) {
      warnings.push("Complex box-shadow detected; only a single simple outer shadow maps reliably to native PPT.");
    }
  });
  (css.match(/\btext-shadow\s*:[^;{}]+/g) || []).forEach(rule => {
    const value = rule.split(":").slice(1).join(":");
    if (splitCssList(value).length > 1) {
      warnings.push("Multiple text-shadow layers detected; use a single simple shadow/glow for editable PPT text.");
    }
  });
}

function checkTags(html, warnings) {
  const tagRe = /<([a-z][\w:-]*)\b([^>]*)>/gi;
  let match;
  while ((match = tagRe.exec(html))) {
    const tag = match[1].toLowerCase();
    const attrs = match[2] || "";
    const ident = `${attrValue(attrs, "id")} ${attrValue(attrs, "class")} ${attrValue(attrs, "role")}`.toLowerCase();
    const style = styleOf(attrs);
    const desc = descriptor(tag, attrs);
    const snapshotIntent = isSnapshotIntent(attrs);

    if (/^(div|section|article|aside|header|footer|figure)$/i.test(tag)) {
      if (/\b(?:background|background-image)\s*:[^;]*url\s*\(/.test(style) && !snapshotIntent) {
        warnings.push(`${desc} uses a CSS background image; use <img> or data-ppt-background.`);
      }
      if (/\b(?:linear-gradient|radial-gradient|conic-gradient)\s*\(/.test(style) && !snapshotIntent) {
        warnings.push(`${desc} uses a CSS gradient; use flat fill or an explicit snapshot exception.`);
      }
      if (/\b(?:filter|backdrop-filter|clip-path|mask|mask-image|-webkit-mask|-webkit-box-reflect|box-reflect)\s*:/.test(style) && !snapshotIntent) {
        warnings.push(`${desc} uses filter/mask/clip-path/reflection; this will not become a clean native PPT shape.`);
      }
      if (/\btransform\s*:[^;]*(?:scale|skew)\s*\(/.test(style)) {
        warnings.push(`${desc} uses transform scale/skew; use fixed geometry for PPTX-bound slides.`);
      }
      if (/\bposition\s*:\s*(?:fixed|sticky)\b/.test(style)) {
        warnings.push(`${desc} uses fixed/sticky positioning; use absolute/static geometry inside the slide.`);
      }
      if (/\b(?:mix-blend-mode\s*:\s*(?!normal\b)|isolation\s*:\s*isolate|transform-style\s*:\s*preserve-3d|perspective\s*:)/.test(style)) {
        warnings.push(`${desc} creates a complex stacking/blending context; prefer simple sibling layers.`);
      }
      if (/\b(table|data-table|grid-table|matrix)\b/.test(ident) && tag !== "table") {
        warnings.push(`${desc} looks like a table built from layout divs; use semantic <table>.`);
      }
      if (/\b(chart|echart|graph|plot|trend|donut|bar-chart|line-chart)\b/.test(ident) &&
          !hasAttr(attrs, "data-ppt-placeholder") &&
          !hasAttr(attrs, "data-ppt-chart") &&
          !snapshotIntent) {
        warnings.push(`${desc} looks like a chart area; add data-ppt-chart with data, data-ppt-placeholder, or data-ppt-snapshot.`);
      }
    }

    if (tag === "canvas" || tag === "video") {
      warnings.push(`${desc} is ${tag}; PPTX export needs a snapshot or native placeholder/chart replacement.`);
    }
    if (tag === "img" && /\.svg(?:[?#].*)?["']?$/i.test(attrValue(attrs, "src"))) {
      warnings.push(`${desc} references an SVG image file; inline simple SVG if the icon should become editable native shapes.`);
    }
    if (hasAttr(attrs, "data-ppt-placeholder") && !attrValue(attrs, "data-ppt-placeholder") && !attrValue(attrs, "id")) {
      warnings.push(`${desc} has an unnamed data-ppt-placeholder; add a stable id or value.`);
    }
    if (hasAttr(attrs, "data-ppt-chart") && !attrValue(attrs, "data-ppt-chart") && !attrValue(attrs, "data-ppt-chart-type")) {
      warnings.push(`${desc} has data-ppt-chart without a chart type; use bar, line, or pie.`);
    }

    const invalidArrow = attrPairs(attrs, [
      "data-ppt-line-start",
      "data-ppt-line-end",
      "data-ppt-begin-arrow",
      "data-ppt-end-arrow",
      "data-ppt-arrow-start",
      "data-ppt-arrow-end",
    ]).find(item => !/^(|none|arrow|triangle|stealth|diamond|oval)$/i.test(item.value));
    if (invalidArrow) warnings.push(`${desc} has unsupported ${invalidArrow.name}="${invalidArrow.value}".`);

    const invalidDash = attrPairs(attrs, ["data-ppt-line-dash"])
      .find(item => !/^(|solid|dash|dashed|dot|dotted|sysdot|sysdash|dashdot|lgdash|longdash|lgdashdot|lgdashdotdot)$/i.test(item.value));
    if (invalidDash) warnings.push(`${desc} has unsupported data-ppt-line-dash="${invalidDash.value}".`);

    const invalidLayer = attrPairs(attrs, ["data-ppt-layer", "data-ppt-z", "data-ppt-z-index"])
      .find(item => item.value === "" || !Number.isFinite(Number(item.value)));
    if (invalidLayer) warnings.push(`${desc} has invalid ${invalidLayer.name}="${invalidLayer.value}"; use a numeric value.`);
  }
}

function checkSvg(html, warnings) {
  const svgRe = /<svg\b([^>]*)>([\s\S]*?)<\/svg>/gi;
  let match;
  while ((match = svgRe.exec(html))) {
    const attrs = match[1] || "";
    const body = match[2] || "";
    const desc = descriptor("svg", attrs);
    if (/<(?:filter|mask|clipPath|linearGradient|radialGradient|pattern|image|foreignObject)\b/i.test(body) ||
        /\b(?:fill|stroke)\s*=\s*["']url\(/i.test(body) ||
        /\b(?:fill|stroke)\s*:\s*url\(/i.test(body)) {
      warnings.push(`${desc} uses SVG effects/gradients/images; it will fall back to a picture, not native icon shapes.`);
    }
    if (/<text\b/i.test(body)) {
      warnings.push(`${desc} contains SVG text; keep text in normal DOM nodes for editable PPT text.`);
    }
    const primitiveCount = (body.match(/<(?:line|polyline|polygon|rect|circle|ellipse|path)\b/gi) || []).length;
    if (primitiveCount > 24) {
      warnings.push(`${desc} has ${primitiveCount} SVG primitives; complex artwork may be slower or less editable than a deliberate image.`);
    }
  }
}

function checkTables(html, warnings) {
  const tableRe = /<table\b([^>]*)>([\s\S]*?)<\/table>/gi;
  let match;
  while ((match = tableRe.exec(html))) {
    const attrs = match[1] || "";
    const body = match[2] || "";
    const desc = descriptor("table", attrs);
    if (!/<tr\b/i.test(body)) warnings.push(`${desc} has no <tr>; native PPT table conversion expects rows.`);
    if (!/<(?:td|th)\b/i.test(body)) warnings.push(`${desc} has no <td>/<th>; native PPT table conversion expects cells.`);
    if (/\browspan\s*=\s*["']?[2-9]/i.test(body)) {
      warnings.push(`${desc} uses rowspan; strict delivery should verify alignment or use --visual-tables.`);
    }
    if (/<(?:img|svg|canvas)\b/i.test(body)) {
      warnings.push(`${desc} contains media; embedded media should usually sit outside native PPT tables.`);
    }
  }
}

function checkManualBullets(html, warnings) {
  const blockRe = /<(p|div|span|h[1-6])\b[^>]*>([\s\S]*?)<\/\1>/gi;
  let match;
  while ((match = blockRe.exec(html))) {
    const raw = match[2].replace(/<[^>]+>/g, "").trimStart();
    if (/^(?:[-*]|\u2022|\u25cf|\u25cb|\u25a0|\u25aa|\u2713)\s+/.test(raw)) {
      warnings.push(`<${match[1].toLowerCase()}> starts with a manual bullet; use <ul><li> for native bullets.`);
    }
  }
}

function scanHtmlSource({ file = "", html = "" } = {}) {
  const cleanHtml = stripComments(html);
  const warnings = [];
  const errors = [];
  const lowerName = file ? path.basename(file).toLowerCase() : "";
  if ((lowerName === "index.html" || lowerName === "index.htm") && /<iframe\b/i.test(cleanHtml)) {
    errors.push("Do not convert an iframe/index overview into PPTX; pass --slides-dir with real slide HTML files.");
  }
  if (/^<iframe\b/i.test(cleanHtml) || /<iframe\b/i.test(cleanHtml)) {
    warnings.push("HTML contains iframe; PPTX conversion usually needs the actual slide HTML, not embedded pages.");
  }
  const css = [...styleBlocks(cleanHtml), ...linkedStyleBlocks(cleanHtml, file, warnings)].join("\n");
  checkCss(css, warnings, { hasSnapshot: hasExplicitSnapshotContract(cleanHtml) });
  checkTags(cleanHtml, warnings);
  checkSvg(cleanHtml, warnings);
  checkTables(cleanHtml, warnings);
  checkManualBullets(cleanHtml, warnings);
  return { file, errors, warnings };
}

function scanHtmlFile(file) {
  return scanHtmlSource({ file, html: fs.readFileSync(file, "utf8") });
}

module.exports = { scanHtmlSource, scanHtmlFile };
