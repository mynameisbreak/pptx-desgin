#!/usr/bin/env node

const fs = require("fs");
const path = require("path");

const KNOWN_PATTERNS = new Set([
  "pyramid-conclusion",
  "issue-tree",
  "funnel",
  "fishbone",
  "pdca-cycle",
  "closed-loop",
  "swot-matrix",
  "two-by-two-matrix",
  "before-after",
  "gap-bridge",
  "roadmap",
  "timeline",
  "process-chain",
  "raci-grid",
  "okr-map",
  "kpi-dashboard",
  "risk-heatmap",
  "priority-matrix",
  "strategy-map",
  "value-chain",
  "stakeholder-map",
  "ecosystem-map",
  "architecture-layer",
  "comparison-cards",
  "decision-tree",
  "problem-solution-impact",
  "three-stage-story",
  "flywheel",
  "waterfall",
  "pareto",
]);

function usage() {
  console.log(`
Usage:
  node scripts/audit-deck-json.js <deck.json> [--strict]

Checks report logic patterns, slot capacity, coordinates, and basic component
shape for template-driven decks.
`);
}

function parseArgs() {
  const args = process.argv.slice(2);
  const opts = { file: "", strict: false };
  for (const arg of args) {
    if (arg === "--help" || arg === "-h") {
      usage();
      process.exit(0);
    }
    if (arg === "--strict") {
      opts.strict = true;
      continue;
    }
    if (!opts.file) {
      opts.file = arg;
      continue;
    }
    throw new Error(`Unknown argument: ${arg}`);
  }
  if (!opts.file) {
    usage();
    throw new Error("Missing deck.json path.");
  }
  return opts;
}

function countZh(text) {
  return Array.from(String(text || "")).filter(ch => /[\u4e00-\u9fff]/.test(ch)).length;
}

function countWordsEn(text) {
  return String(text || "")
    .replace(/[\u4e00-\u9fff]/g, " ")
    .trim()
    .split(/\s+/)
    .filter(Boolean).length;
}

function hasNumber(value) {
  return Number.isFinite(Number(value));
}

function checkBox(owner, item, issues) {
  for (const key of ["x", "y", "w", "h"]) {
    if (!hasNumber(item[key])) issues.push(`${owner} is missing numeric ${key}.`);
  }
  if (hasNumber(item.w) && Number(item.w) <= 0) issues.push(`${owner} has non-positive width.`);
  if (hasNumber(item.h) && Number(item.h) <= 0) issues.push(`${owner} has non-positive height.`);
}

function auditDeck(deck) {
  const issues = [];
  const warnings = [];
  const slides = Array.isArray(deck.slides) ? deck.slides : [];

  if (!deck.meta) warnings.push("deck.meta is missing.");
  if (slides.length === 0) issues.push("deck.slides is empty or missing.");

  slides.forEach((slide, slideIndex) => {
    const slideId = slide.id || `slide[${slideIndex}]`;
    if (!slide.id) issues.push(`Slide ${slideIndex + 1} is missing id.`);
    if (!slide.type) warnings.push(`${slideId} is missing type.`);
    if (!slide.layoutVariant) warnings.push(`${slideId} is missing layoutVariant.`);

    if (slide.logicPattern && !KNOWN_PATTERNS.has(slide.logicPattern)) {
      issues.push(`${slideId} has unknown logicPattern "${slide.logicPattern}".`);
    }

    const slots = Array.isArray(slide.slots) ? slide.slots : [];
    if (slide.logicPattern && slots.length === 0) {
      warnings.push(`${slideId} uses logicPattern "${slide.logicPattern}" but has no slots.`);
    }

    const roleFontSizes = new Map();
    slots.forEach((slot, slotIndex) => {
      const slotId = slot.id || `${slideId}.slot[${slotIndex}]`;
      if (!slot.id) issues.push(`${slideId} slot ${slotIndex + 1} is missing id.`);
      if (!slot.role) issues.push(`${slotId} is missing role.`);
      checkBox(slotId, slot, issues);

      const capacity = slot.capacity || {};
      if (!slot.capacity) warnings.push(`${slotId} is missing capacity.`);
      if (capacity.maxCharsZh && countZh(slot.text) > Number(capacity.maxCharsZh)) {
        warnings.push(`${slotId} exceeds maxCharsZh (${countZh(slot.text)} > ${capacity.maxCharsZh}).`);
      }
      if (capacity.maxWordsEn && countWordsEn(slot.text) > Number(capacity.maxWordsEn)) {
        warnings.push(`${slotId} exceeds maxWordsEn (${countWordsEn(slot.text)} > ${capacity.maxWordsEn}).`);
      }
      if (String(slot.text || "").trim().endsWith("...")) {
        warnings.push(`${slotId} ends with ellipsis; shorten or split instead of truncating.`);
      }

      if (slot.role && capacity.fontSize) {
        const existing = roleFontSizes.get(slot.role);
        if (existing && existing !== Number(capacity.fontSize)) {
          warnings.push(`${slideId} role "${slot.role}" uses inconsistent font sizes (${existing}, ${capacity.fontSize}).`);
        } else {
          roleFontSizes.set(slot.role, Number(capacity.fontSize));
        }
      }
    });

    const components = Array.isArray(slide.components) ? slide.components : [];
    components.forEach((component, componentIndex) => {
      const componentId = component.id || `${slideId}.component[${componentIndex}]`;
      if (!component.id) warnings.push(`${slideId} component ${componentIndex + 1} is missing id.`);
      if (!component.type) warnings.push(`${componentId} is missing type.`);
      checkBox(componentId, component, warnings);
    });
  });

  return { slideCount: slides.length, issues, warnings };
}

function printSummary(file, summary) {
  console.log("Deck JSON Audit");
  console.log(`File: ${file}`);
  console.log(`Slides: ${summary.slideCount}`);
  if (summary.issues.length) {
    console.log("\nErrors:");
    summary.issues.forEach(issue => console.log(`- ${issue}`));
  }
  if (summary.warnings.length) {
    console.log("\nWarnings:");
    summary.warnings.forEach(warning => console.log(`- ${warning}`));
  }
  if (!summary.issues.length && !summary.warnings.length) {
    console.log("\nResult: PASS");
  } else if (!summary.issues.length) {
    console.log("\nResult: PASS with warnings");
  } else {
    console.log("\nResult: FAIL");
  }
}

if (require.main === module) {
  try {
    const opts = parseArgs();
    const resolved = path.resolve(process.cwd(), opts.file);
    const deck = JSON.parse(fs.readFileSync(resolved, "utf8"));
    const summary = auditDeck(deck);
    printSummary(resolved, summary);
    if (summary.issues.length || (opts.strict && summary.warnings.length)) process.exit(1);
  } catch (err) {
    console.error(`Error: ${err.message}`);
    process.exit(1);
  }
} else {
  module.exports = { auditDeck };
}
