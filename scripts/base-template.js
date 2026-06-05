#!/usr/bin/env node

/**
 * base-template.js — 基础模版
 *
 * 将 assets/ppt-base-template/PPT基础模版.html 的视觉元素
 * 映射到 PptxGenJS 的 LAYOUT_16x9 (10"×5.625") 画布。
 *
 * 包含：
 *   - image5.png：右下角装饰大图
 *   - image1.png：右上角 logo 小图
 *   - 标题栏：页码 + 页面标题，颜色 #0b6c9b
 *
 * 用法：
 *   const { applyBaseTemplate } = require("./base-template");
 *   applyBaseTemplate(slide, pres, theme, { number: "01", title: "页面标题" });
 *
 * 坐标换算自原始 EMU (LAYOUT_WIDE 13.333"×7.5") × 0.75 → LAYOUT_16x9 (10"×5.625")
 */

const path = require("path");

const TEMPLATE_DIR = path.resolve(__dirname, "..", "assets", "ppt-base-template");

// LAYOUT_16x9 坐标（由原始 EMU × 0.75 缩放而来）
const LAYOUT = {
  // image5.png — 右下装饰大图
  // 原 EMU: x=8467090 y=3250225 cx=3724910 cy=3607775
  image5: { x: 6.94, y: 2.67, w: 3.06, h: 2.96 },

  // image1.png — 右上 logo 小图
  // 原 EMU: x=10086535 y=225118 cx=1814284 cy=434369
  image1: { x: 8.27, y: 0.18, w: 1.49, h: 0.36 },

  // 标题栏
  // 原 HTML: left=80px top=70px at 96dpi in WIDE
  titleBar: { x: 0.63, y: 0.55, w: 7.5, h: 0.65 },

  // 标题栏颜色 rgb(11, 108, 155)
  titleColor: "0b6c9b",
};

/**
 * 在 slide 上叠加基础模版元素
 * 在 compile.js 中于 createSlide() 之后调用，使模版元素位于内容之上
 *
 * @param {Object} slide  - PptxGenJS slide 对象
 * @param {Object} pres   - PptxGenJS presentation 对象
 * @param {Object} theme  - 主题对象
 * @param {Object} meta   - { number: "01", title: "页面标题", skipImages: false }
 */
function applyBaseTemplate(slide, pres, theme, meta = {}) {
  const { number = "", title = "", skipImages = false } = meta;

  // --- 底图（可选跳过，如封面页） ---
  if (!skipImages) {
    // image5.png — 右下装饰大图
    const img5Path = path.join(TEMPLATE_DIR, "模版底图", "image5.png");
    slide.addImage({
      path: img5Path,
      x: LAYOUT.image5.x,
      y: LAYOUT.image5.y,
      w: LAYOUT.image5.w,
      h: LAYOUT.image5.h,
    });

    // image1.png — 右上 logo 小图
    const img1Path = path.join(TEMPLATE_DIR, "模版底图", "image1.png");
    slide.addImage({
      path: img1Path,
      x: LAYOUT.image1.x,
      y: LAYOUT.image1.y,
      w: LAYOUT.image1.w,
      h: LAYOUT.image1.h,
    });
  }

  // --- 标题栏 ---
  if (number || title) {
    const titleParts = [];

    if (number) {
      titleParts.push({
        text: number,
        options: {
          fontSize: 28,
          fontFace: "Microsoft YaHei",
          bold: true,
          color: LAYOUT.titleColor,
        },
      });
    }

    if (number && title) {
      titleParts.push({
        text: "  ",
        options: { fontSize: 28, fontFace: "Microsoft YaHei", color: LAYOUT.titleColor },
      });
    }

    if (title) {
      titleParts.push({
        text: title,
        options: {
          fontSize: 22,
          fontFace: "Microsoft YaHei",
          color: LAYOUT.titleColor,
        },
      });
    }

    slide.addText(titleParts, {
      x: LAYOUT.titleBar.x,
      y: LAYOUT.titleBar.y,
      w: LAYOUT.titleBar.w,
      h: LAYOUT.titleBar.h,
      align: "left",
      valign: "middle",
      margin: 0,
    });
  }
}

/**
 * 内容安全区域（避开模版元素的区域）
 * 供 slide 作者参考，内容应尽量控制在此区域内
 */
const SAFE_CONTENT = {
  x: 0.5,
  y: 1.3,         // 标题栏下方
  w: 6.3,          // 避开右下 image5
  h: 3.8,          // y: 1.3 → 5.1
};

module.exports = { applyBaseTemplate, LAYOUT, SAFE_CONTENT };
