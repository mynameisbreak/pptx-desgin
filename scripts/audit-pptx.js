#!/usr/bin/env node

const fs = require("fs");
const path = require("path");
const JSZip = require("jszip");
// image-size 可选：缺失时跳过 ppi 检测，仅做图片体积门禁。
let imageSize = null;
try { ({ imageSize } = require("image-size")); } catch (_) { imageSize = null; }

const EMU_PER_IN = 914400;
const USER_CWD = process.env.INIT_CWD || process.cwd();
const DEFAULTS = {
  expectedWidth: 40 / 3,
  expectedHeight: 7.5,
  minFont: 10,
  preferredMinFont: 12,
  minSingleLineSlack: 1.08,
  rasterHeavyPics: 3,
  rasterHeavyMinChars: 20,
  minTextLift: 0.85,
  maxImageCoverage: 0.75,
  maxSnapshotCoverage: 0.5,
  maxImageKB: 300,   // 单图体积告警阈值(KB)：超限易在"复制元素到其他 PPTX"时拖垮目标文件
  maxImagePpi: 200,  // 单图分辨率过剩告警阈值(ppi)：屏幕/投影仅需 ~150ppi
  strict: false,
};

function usage() {
  console.log(`
Usage:
  node scripts/audit-pptx.js <file.pptx> [--strict]

Options:
  --expected-width <in>       Default: 13.333
  --expected-height <in>      Default: 7.5
  --min-font <pt>             Hard minimum. Default: 10
  --preferred-min-font <pt>   Warning threshold. Default: 12
  --min-single-line-slack <n> Warning threshold for text box width vs estimated text width. Default: 1.08
  --raster-heavy-pics <n>     Picture count that flags a "raster-heavy" slide. Default: 3
  --raster-heavy-min-chars <n> Editable-char floor below which a raster-heavy slide warns. Default: 20
  --min-text-lift <ratio>     Warn when a sibling manifest's text-lift ratio is below this. Default: 0.85
  --max-image-kb <n>          Warn when a single image exceeds this size in KB. Default: 300
  --max-image-ppi <n>         Warn when an image's pixel density exceeds this. Default: 200
  --max-image-coverage <n>    Warn when an image covers this share of a slide. Default: 0.75
  --max-snapshot-coverage <n> Warn when manifest snapshot coverage exceeds this. Default: 0.5
  --strict                    Exit non-zero on warnings as well as errors.
`);
}

function parseArgs() {
  const args = process.argv.slice(2);
  const opts = { ...DEFAULTS, file: "" };
  for (let i = 0; i < args.length; i++) {
    const arg = args[i];
    const next = args[i + 1];
    if (arg === "--help" || arg === "-h") {
      usage();
      process.exit(0);
    } else if (arg === "--strict") {
      opts.strict = true;
    } else if (arg === "--expected-width" && next) {
      opts.expectedWidth = Number(next);
      i++;
    } else if (arg === "--expected-height" && next) {
      opts.expectedHeight = Number(next);
      i++;
    } else if (arg === "--min-font" && next) {
      opts.minFont = Number(next);
      i++;
    } else if (arg === "--preferred-min-font" && next) {
      opts.preferredMinFont = Number(next);
      i++;
    } else if (arg === "--min-single-line-slack" && next) {
      opts.minSingleLineSlack = Number(next);
      i++;
    } else if (arg === "--raster-heavy-pics" && next) {
      opts.rasterHeavyPics = Number(next);
      i++;
    } else if (arg === "--raster-heavy-min-chars" && next) {
      opts.rasterHeavyMinChars = Number(next);
      i++;
    } else if (arg === "--min-text-lift" && next) {
      opts.minTextLift = Number(next);
      i++;
    } else if (arg === "--max-image-kb" && next) {
      opts.maxImageKB = Number(next);
      i++;
    } else if (arg === "--max-image-ppi" && next) {
      opts.maxImagePpi = Number(next);
      i++;
    } else if (arg === "--max-image-coverage" && next) {
      opts.maxImageCoverage = Number(next);
      i++;
    } else if (arg === "--max-snapshot-coverage" && next) {
      opts.maxSnapshotCoverage = Number(next);
      i++;
    } else if (!opts.file) {
      opts.file = arg;
    } else {
      throw new Error(`Unknown argument: ${arg}`);
    }
  }
  if (!opts.file) {
    usage();
    throw new Error("Missing PPTX file path.");
  }
  return opts;
}

function relRound(value) {
  return Math.round(value * 1000) / 1000;
}

function readRequired(zip, fileName) {
  const file = zip.file(fileName);
  if (!file) throw new Error(`PPTX is missing ${fileName}`);
  return file.async("string");
}

function slideNumber(fileName) {
  const match = fileName.match(/slide(\d+)\.xml$/);
  return match ? Number(match[1]) : 0;
}

function extractFontSizes(xml) {
  return Array.from(xml.matchAll(/<a:rPr\b[^>]*\bsz="(\d+)"/g))
    .map(match => Number(match[1]) / 100);
}

function decodeXmlText(value) {
  return String(value || "")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, "\"")
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function textWidthFactor(text) {
  let factor = 0;
  for (const ch of text) {
    if (/\s/.test(ch)) factor += 0.3;
    else if (/[\u4e00-\u9fff]/.test(ch)) factor += 1;
    else if (/[A-Z0-9]/.test(ch)) factor += 0.62;
    else factor += 0.52;
  }
  return factor;
}

function estimateNarrowTextBoxes(xml, minSlack) {
  if (!Number.isFinite(minSlack) || minSlack <= 0) minSlack = DEFAULTS.minSingleLineSlack;
  const narrow = [];
  const shapeMatches = xml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g);

  for (const shapeMatch of shapeMatches) {
    const shape = shapeMatch[0];
    const text = Array.from(shape.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g))
      .map(match => decodeXmlText(match[1]))
      .join("");
    if (!text || /\r|\n/.test(text)) continue;
    if (text.length > 28 && /[，。；：,.!?！？]/.test(text)) continue;

    const extMatch = shape.match(/<a:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/);
    const sizeMatch = shape.match(/<a:rPr\b[^>]*\bsz="(\d+)"/) || shape.match(/<a:defRPr\b[^>]*\bsz="(\d+)"/);
    if (!extMatch || !sizeMatch) continue;

    const widthPt = Number(extMatch[1]) / EMU_PER_IN * 72;
    const fontPt = Number(sizeMatch[1]) / 100;
    if (!Number.isFinite(widthPt) || !Number.isFinite(fontPt) || fontPt <= 0) continue;

    const estimatedTextWidth = textWidthFactor(text) * fontPt;
    if (estimatedTextWidth <= 0) continue;
    const slack = widthPt / estimatedTextWidth;
    if (slack < minSlack) narrow.push({ text: text.slice(0, 28), slack: relRound(slack) });
  }

  return narrow;
}

// Total non-whitespace characters inside editable <a:t> runs. This is the
// PPTX-side proxy for "how much text is actually editable" (the DOM-truth
// text-lift ratio lives in the sibling manifest written by html-to-pptx).
function editableCharsIn(xml) {
  return Array.from(xml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g))
    .reduce((total, match) => total + decodeXmlText(match[1]).replace(/\s+/g, "").length, 0);
}

// Read the decision manifest html-to-pptx writes beside the PPTX, if present.
// Returns null when absent (non-fatal) so this audit still works on any PPTX.
function readSiblingManifest(pptxPath) {
  const manifestPath = path.join(
    path.dirname(pptxPath),
    `${path.basename(pptxPath, ".pptx")}.manifest.json`
  );
  if (!fs.existsSync(manifestPath)) return null;
  try {
    const data = JSON.parse(fs.readFileSync(manifestPath, "utf8"));
    const summary = data && data.summary ? data.summary : {};
    const byDecision = summary.byDecision && typeof summary.byDecision === "object"
      ? summary.byDecision
      : {};
    return {
      path: manifestPath,
      textLiftRatio: Number.isFinite(summary.textLiftRatio) ? summary.textLiftRatio : null,
      editableChars: Number.isFinite(summary.editableChars) ? summary.editableChars : null,
      bakedChars: Number.isFinite(summary.bakedChars) ? summary.bakedChars : null,
      totalChars: Number.isFinite(summary.totalChars) ? summary.totalChars : null,
      byDecision,
      nativeShapes: Number.isFinite(summary.nativeShapes) ? summary.nativeShapes : (byDecision["native-shape"] || 0),
      nativeImages: Number.isFinite(summary.nativeImages) ? summary.nativeImages : (byDecision["native-image"] || 0),
      nativeIcons: Number.isFinite(summary.nativeIcons) ? summary.nativeIcons : (byDecision["native-icon"] || 0),
      iconFallbacks: Number.isFinite(summary.iconFallbacks) ? summary.iconFallbacks : (byDecision["svg-fallback-image"] || 0),
      nativeCharts: Number.isFinite(summary.nativeCharts) ? summary.nativeCharts : (byDecision["native-chart"] || 0),
      invalidCharts: Number.isFinite(summary.invalidCharts) ? summary.invalidCharts : (byDecision["chart-invalid"] || 0),
      snapshotModules: Number.isFinite(summary.snapshotModules) ? summary.snapshotModules : (byDecision.snapshot || 0),
      bypassedSnapshots: Number.isFinite(summary.bypassedSnapshots) ? summary.bypassedSnapshots : (byDecision["snapshot-bypassed"] || 0),
      largeSnapshots: Number.isFinite(summary.largeSnapshots) ? summary.largeSnapshots : 0,
      maxSnapshotCoverage: Number.isFinite(summary.maxSnapshotCoverage) ? summary.maxSnapshotCoverage : null,
      nativeTables: Number.isFinite(summary.nativeTables) ? summary.nativeTables : (byDecision["native-table"] || 0),
      directImages: Number.isFinite(summary.directImages) ? summary.directImages : null,
      screenshotImages: Number.isFinite(summary.screenshotImages) ? summary.screenshotImages : null,
      nativeSafetyWarnings: Array.isArray(summary.nativeSafetyWarnings) ? summary.nativeSafetyWarnings : [],
    };
  } catch (err) {
    return { path: manifestPath, error: err.message };
  }
}

function classifySlide(xml) {
  const textRuns = (xml.match(/<a:t>/g) || []).length;
  const pics = (xml.match(/<p:pic\b/g) || []).length;
  const tables = (xml.match(/<a:tbl\b/g) || []).length;
  const noAutofit = (xml.match(/<a:noAutofit\/>/g) || []).length;
  const normAutofit = (xml.match(/<a:normAutofit\b/g) || []).length;
  const spAutoFit = (xml.match(/<a:spAutoFit\/>/g) || []).length;
  const fixedLineSpacing = (xml.match(/<a:spcPts\b/g) || []).length;
  const multipleLineSpacing = (xml.match(/<a:spcPct\b/g) || []).length;
  const editableChars = editableCharsIn(xml);
  return { textRuns, pics, tables, noAutofit, normAutofit, spAutoFit, fixedLineSpacing, multipleLineSpacing, editableChars };
}

// 遍历每页图片，按"体积超限"和"分辨率(ppi)过剩"两类告警。
// ppi = 图片像素宽 / 在 slide 上的显示宽(英寸)；image-size 缺失时只检测体积。
// 解析 slideN.xml.rels 把 rId 映射到 media，再用 <p:pic> 的 <a:ext> 取显示尺寸。
async function analyzeImages(zip, slideFiles, opts) {
  const big = [];
  const heavy = [];
  const covering = [];
  const seen = new Set();
  for (const slideFile of slideFiles) {
    const slideNum = slideNumber(slideFile);
    const relsName = slideFile.replace(/^(ppt\/slides\/)(slide\d+\.xml)$/, "$1_rels/$2.rels");
    const relsFile = zip.file(relsName);
    if (!relsFile) continue;
    const relsXml = await relsFile.async("string");
    const ridToMedia = {};
    for (const m of relsXml.matchAll(/<Relationship\b[^>]*?\bId="([^"]+)"[^>]*?\bTarget="[^"]*\/media\/([^"\/]+)"/g)) {
      ridToMedia[m[1]] = m[2];
    }
    const xml = await zip.file(slideFile).async("string");
    for (const pic of xml.matchAll(/<p:pic\b[\s\S]*?<\/p:pic>/g)) {
      const blip = pic[0].match(/<a:blip\b[^>]*?\br:embed="([^"]+)"/);
      const ext = pic[0].match(/<a:ext\b[^>]*?\bcx="(\d+)"[^>]*?\bcy="(\d+)"/);
      if (!blip || !ext) continue;
      const media = ridToMedia[blip[1]];
      if (!media || seen.has(media)) continue;
      seen.add(media);
      const file = zip.file(`ppt/media/${media}`);
      if (!file) continue;
      const buf = await file.async("nodebuffer");
      const kb = buf.length / 1024;
      if (kb > opts.maxImageKB) big.push({ slide: slideNum, media, kb: Math.round(kb) });
      const dispWIn = Number(ext[1]) / EMU_PER_IN;
      const dispHIn = Number(ext[2]) / EMU_PER_IN;
      const slideArea = Math.max(0.01, opts.expectedWidth * opts.expectedHeight);
      const coverage = (dispWIn * dispHIn) / slideArea;
      if (coverage > opts.maxImageCoverage) {
        covering.push({ slide: slideNum, media, coverage: relRound(coverage) });
      }
      if (imageSize) {
        try {
          const px = imageSize(buf);
          if (dispWIn > 0 && px && px.width) {
            const ppi = px.width / dispWIn;
            if (ppi > opts.maxImagePpi) heavy.push({ slide: slideNum, media, ppi: Math.round(ppi) });
          }
        } catch (_) { /* ignore unreadable image */ }
      }
    }
  }
  return { big, heavy, covering };
}

async function audit(opts) {
  const resolved = path.isAbsolute(opts.file) ? opts.file : path.resolve(USER_CWD, opts.file);
  if (!fs.existsSync(resolved)) throw new Error(`File not found: ${resolved}`);

  const zip = await JSZip.loadAsync(fs.readFileSync(resolved));
  const issues = [];
  const warnings = [];
  const presentationXml = await readRequired(zip, "ppt/presentation.xml");
  const sizeMatch = presentationXml.match(/<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
  if (!sizeMatch) throw new Error("PPTX is missing presentation slide size.");

  const widthIn = Number(sizeMatch[1]) / EMU_PER_IN;
  const heightIn = Number(sizeMatch[2]) / EMU_PER_IN;
  const widthDelta = Math.abs(widthIn - opts.expectedWidth);
  const heightDelta = Math.abs(heightIn - opts.expectedHeight);
  if (widthDelta > 0.01 || heightDelta > 0.01) {
    issues.push(
      `Slide size is ${relRound(widthIn)} x ${relRound(heightIn)} in; expected ${relRound(opts.expectedWidth)} x ${relRound(opts.expectedHeight)} in.`
    );
  }

  const slideFiles = Object.keys(zip.files)
    .filter(fileName => /^ppt\/slides\/slide\d+\.xml$/.test(fileName))
    .sort((a, b) => slideNumber(a) - slideNumber(b));
  if (slideFiles.length === 0) issues.push("No slide XML files found.");

  let totalTextRuns = 0;
  let totalPictures = 0;
  let totalTables = 0;
  let totalNoAutofit = 0;
  let totalNormAutofit = 0;
  let totalSpAutoFit = 0;
  let totalFixedLineSpacing = 0;
  let totalMultipleLineSpacing = 0;
  let totalEditableChars = 0;
  const fontSizes = [];
  const rasterOnlySlides = [];
  const rasterHeavySlides = [];
  const autofitSlides = [];
  const fixedLineSpacingSlides = [];
  const narrowTextBoxSlides = [];

  for (const slideFile of slideFiles) {
    const xml = await zip.file(slideFile).async("string");
    const slideStats = classifySlide(xml);
    const sizes = extractFontSizes(xml);
    fontSizes.push(...sizes);
    totalTextRuns += slideStats.textRuns;
    totalPictures += slideStats.pics;
    totalTables += slideStats.tables;
    totalNoAutofit += slideStats.noAutofit;
    totalNormAutofit += slideStats.normAutofit;
    totalSpAutoFit += slideStats.spAutoFit;
    totalFixedLineSpacing += slideStats.fixedLineSpacing;
    totalMultipleLineSpacing += slideStats.multipleLineSpacing;
    totalEditableChars += slideStats.editableChars;
    const isRasterOnly = slideStats.textRuns === 0 && slideStats.pics > 0;
    if (isRasterOnly) rasterOnlySlides.push(slideNumber(slideFile));
    if (!isRasterOnly &&
        slideStats.pics >= opts.rasterHeavyPics &&
        slideStats.editableChars < opts.rasterHeavyMinChars) {
      rasterHeavySlides.push({ slide: slideNumber(slideFile), pics: slideStats.pics, chars: slideStats.editableChars });
    }
    if (slideStats.normAutofit > 0 || slideStats.spAutoFit > 0) autofitSlides.push(slideNumber(slideFile));
    if (slideStats.fixedLineSpacing > 0) fixedLineSpacingSlides.push(slideNumber(slideFile));
    const narrowTextBoxes = estimateNarrowTextBoxes(xml, opts.minSingleLineSlack);
    if (narrowTextBoxes.length > 0) {
      narrowTextBoxSlides.push({ slide: slideNumber(slideFile), count: narrowTextBoxes.length, sample: narrowTextBoxes[0] });
    }
  }

  const imageStats = await analyzeImages(zip, slideFiles, opts);
  imageStats.big.forEach(item => warnings.push(
    `Image ${item.media} (slide ${item.slide}) is ${item.kb}KB > ${opts.maxImageKB}KB; oversized images bloat the file and any PPTX an element is copied into.`
  ));
  imageStats.heavy.forEach(item => warnings.push(
    `Image ${item.media} (slide ${item.slide}) renders at ~${item.ppi}ppi > ${opts.maxImagePpi}; resolution exceeds what screens/projectors need.`
  ));
  imageStats.covering.forEach(item => warnings.push(
    `Image ${item.media} (slide ${item.slide}) covers ${item.coverage} of the slide area; verify this is an intentional photo/background, not a rasterized slide.`
  ));

  const sortedFonts = [...fontSizes].sort((a, b) => a - b);
  const belowMin = fontSizes.filter(size => size < opts.minFont);
  const belowPreferred = fontSizes.filter(size => size < opts.preferredMinFont);
  if (belowMin.length > 0) {
    issues.push(`${belowMin.length} text runs are below ${opts.minFont}pt. Minimum observed: ${sortedFonts[0]}pt.`);
  } else if (belowPreferred.length > 0) {
    warnings.push(`${belowPreferred.length} text runs are below preferred ${opts.preferredMinFont}pt. Minimum observed: ${sortedFonts[0]}pt.`);
  }

  if (totalTextRuns > 0 && totalNoAutofit === 0) {
    warnings.push("Editable text exists, but no <a:noAutofit/> markers were found.");
  }
  if (autofitSlides.length > 0) {
    issues.push(`Autofit markers found on slide(s): ${autofitSlides.join(", ")}.`);
  }
  if (fixedLineSpacingSlides.length > 0) {
    warnings.push(`Fixed line spacing found on slide(s): ${fixedLineSpacingSlides.join(", ")}. Prefer multiple line spacing so WPS line spacing controls remain editable.`);
  }
  if (narrowTextBoxSlides.length > 0) {
    warnings.push(
      `Potential narrow text boxes on slide(s): ${narrowTextBoxSlides.map(item => `${item.slide} (${item.count}, sample="${item.sample.text}", slack=${item.sample.slack})`).join("; ")}.`
    );
  }
  if (rasterOnlySlides.length > 0) {
    warnings.push(`Slide(s) appear raster-only with pictures but no editable text: ${rasterOnlySlides.join(", ")}.`);
  }
  if (rasterHeavySlides.length > 0) {
    warnings.push(
      `Slide(s) are raster-heavy with little editable text: ${rasterHeavySlides.map(item => `${item.slide} (${item.pics} pics, ${item.chars} chars)`).join(", ")}. Text may be trapped in screenshot layers instead of being editable.`
    );
  }

  const manifest = readSiblingManifest(resolved);
  if (manifest && manifest.error) {
    warnings.push(`A sibling manifest exists but could not be read (${manifest.error}); the text-lift metric is unavailable.`);
  }
  if (manifest && Number.isFinite(manifest.textLiftRatio) && manifest.textLiftRatio < opts.minTextLift) {
    warnings.push(
      `Sibling manifest reports text-lift ratio ${relRound(manifest.textLiftRatio)} (below ${opts.minTextLift}); much of the source text may be trapped in screenshot layers rather than editable.`
    );
  }
  if (manifest &&
      Number.isFinite(manifest.snapshotModules) &&
      manifest.snapshotModules >= opts.rasterHeavyPics &&
      (!Number.isFinite(manifest.nativeShapes) || manifest.nativeShapes === 0)) {
    warnings.push(
      `Sibling manifest reports ${manifest.snapshotModules} snapshot modules and 0 native shapes; verify ordinary cards, dividers, circles, and panels were not rasterized.`
    );
  }
  if (manifest && Number.isFinite(manifest.iconFallbacks) && manifest.iconFallbacks > 0) {
    warnings.push(
      `Sibling manifest reports ${manifest.iconFallbacks} SVG icon fallback image(s); verify icons that need editability were converted to native icon shapes or replaced with simpler line SVG.`
    );
  }
  if (manifest && Number.isFinite(manifest.invalidCharts) && manifest.invalidCharts > 0) {
    warnings.push(
      `Sibling manifest reports ${manifest.invalidCharts} invalid data-ppt-chart element(s); add supported chart type and local JSON data, or mark the chart as an intentional snapshot/placeholder.`
    );
  }
  if (manifest && Number.isFinite(manifest.largeSnapshots) && manifest.largeSnapshots > 0) {
    warnings.push(
      `Sibling manifest reports ${manifest.largeSnapshots} large snapshot module(s); add explicit allow markers only when these are intentional raster visuals.`
    );
  }
  if (manifest && Number.isFinite(manifest.maxSnapshotCoverage) && manifest.maxSnapshotCoverage > opts.maxSnapshotCoverage) {
    warnings.push(
      `Sibling manifest max snapshot coverage is ${relRound(manifest.maxSnapshotCoverage)}, above ${opts.maxSnapshotCoverage}; large screenshot layers may make the slide hard to edit/copy.`
    );
  }
  if (manifest && Array.isArray(manifest.nativeSafetyWarnings) && manifest.nativeSafetyWarnings.length > 0) {
    manifest.nativeSafetyWarnings.forEach(warning => warnings.push(`Native safety: ${warning}`));
  }

  const summary = {
    file: resolved,
    slideCount: slideFiles.length,
    widthIn: relRound(widthIn),
    heightIn: relRound(heightIn),
    textRuns: totalTextRuns,
    pictures: totalPictures,
    tables: totalTables,
    noAutofit: totalNoAutofit,
    editableChars: totalEditableChars,
    fixedLineSpacing: totalFixedLineSpacing,
    multipleLineSpacing: totalMultipleLineSpacing,
    fontMin: sortedFonts.length ? sortedFonts[0] : 0,
    fontMax: sortedFonts.length ? sortedFonts[sortedFonts.length - 1] : 0,
    belowMin: belowMin.length,
    belowPreferred: belowPreferred.length,
    manifest,
    oversizedImages: imageStats.big.length,
    overPpiImages: imageStats.heavy.length,
    largeCoverageImages: imageStats.covering.length,
    maxImageKB: opts.maxImageKB,
    maxImagePpi: opts.maxImagePpi,
    maxImageCoverage: opts.maxImageCoverage,
    issues,
    warnings,
  };

  return summary;
}

function printSummary(summary, strict = false) {
  console.log("PPTX Audit");
  console.log(`File: ${summary.file}`);
  console.log(`Slides: ${summary.slideCount}`);
  console.log(`Canvas: ${summary.widthIn} x ${summary.heightIn} in`);
  console.log(`Objects: text=${summary.textRuns} pictures=${summary.pictures} tables=${summary.tables} noAutofit=${summary.noAutofit}`);
  console.log(`Editable chars (pptx runs): ${summary.editableChars}`);
  if (summary.manifest && Number.isFinite(summary.manifest.textLiftRatio)) {
    console.log(`Text lift [manifest, DOM source]: ${relRound(summary.manifest.textLiftRatio)} (editable=${summary.manifest.editableChars} baked=${summary.manifest.bakedChars})`);
    console.log(
      `Manifest routing: nativeShapes=${summary.manifest.nativeShapes} nativeIcons=${summary.manifest.nativeIcons} iconFallbacks=${summary.manifest.iconFallbacks} nativeImages=${summary.manifest.nativeImages} directImages=${summary.manifest.directImages} screenshotImages=${summary.manifest.screenshotImages} snapshots=${summary.manifest.snapshotModules} bypassed=${summary.manifest.bypassedSnapshots} maxSnapshotCoverage=${summary.manifest.maxSnapshotCoverage} nativeTables=${summary.manifest.nativeTables} nativeCharts=${summary.manifest.nativeCharts} invalidCharts=${summary.manifest.invalidCharts}`
    );
  } else if (summary.manifest && summary.manifest.error) {
    console.log(`Text lift: manifest present but unreadable (${summary.manifest.error})`);
  } else if (summary.manifest) {
    console.log(`Text lift: manifest present but no ratio`);
  } else {
    console.log(`Text lift: n/a (no sibling manifest; run html-to-pptx to record one)`);
  }
  console.log(`Line spacing: fixed=${summary.fixedLineSpacing} multiple=${summary.multipleLineSpacing}`);
  console.log(`Fonts: ${summary.fontMin}-${summary.fontMax}pt; belowMin=${summary.belowMin}; belowPreferred=${summary.belowPreferred}`);
  console.log(`Images: oversized=${summary.oversizedImages || 0} over-ppi=${summary.overPpiImages || 0} large-coverage=${summary.largeCoverageImages || 0} (thresholds ${summary.maxImageKB}KB / ${summary.maxImagePpi}ppi / coverage>${summary.maxImageCoverage})`);
  if (summary.issues.length > 0) {
    console.log("\nErrors:");
    summary.issues.forEach(issue => console.log(`- ${issue}`));
  }
  if (summary.warnings.length > 0) {
    console.log("\nWarnings:");
    summary.warnings.forEach(warning => console.log(`- ${warning}`));
  }
  if (summary.issues.length === 0 && summary.warnings.length === 0) {
    console.log("\nResult: PASS");
  } else if (summary.issues.length === 0 && strict) {
    console.log("\nResult: FAIL (strict warnings)");
  } else if (summary.issues.length === 0) {
    console.log("\nResult: PASS with warnings");
  } else {
    console.log("\nResult: FAIL");
  }
}

if (require.main === module) {
  (async () => {
    const opts = parseArgs();
    const summary = await audit(opts);
    printSummary(summary, opts.strict);
    if (summary.issues.length > 0 || (opts.strict && summary.warnings.length > 0)) {
      process.exit(1);
    }
  })().catch(err => {
    console.error(`Error: ${err.message}`);
    process.exit(1);
  });
} else {
  module.exports = { audit };
}
