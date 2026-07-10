# PPTX 加严 QA

仅在正式交付、复杂页面、明显布局风险或用户要求评审时读取本文件。简单 deck 默认按 `SKILL.md` 的轻量验证执行。

## 默认验证

- 运行对应 compile/export 命令。
- 确认输出 `.pptx` 存在且大小正常。
- 对 PPTX 输出运行：

```bash
npm --prefix scripts run audit-pptx -- <output.pptx>
```

## 风险门控

| 风险 | 需要拦截的表现 | 优先修复 |
|---|---|---|
| P0 文件损坏 | PPTX 无法打开，XML 损坏，slide size 异常 | 查 `#` 颜色、8 位 hex、负 shadow offset、复用 option object |
| P0 内容缺失 | 标题/正文缺页，HTML-to-PPTX 后文字没有变成可编辑文本 | 查 compile/export 日志、manifest、`audit-pptx` |
| P1 可读性差 | 文字溢出、重叠、表格太密、正文低于 10pt | 拆页、放大字号、减列减字 |
| P1 复制兼容差 | 输出不是标准宽屏，文本框太窄，`audit-pptx` 报 raster-heavy 或低 text lift | 用标准画布、增加文本框余量、减少截图文字 |
| P2 设计不一致 | 颜色/字体/圆角/阴影/页码跨页不一致 | 回到 theme 与组件模板 |

## 可选加严

- 需要核对文字完整性时，用 `python -m markitdown output.pptx` 或等效工具抽取文本。
- 外部正式交付时，至少用一个本机演示软件打开；跨 Office/WPS/LibreOffice 兼容性只在用户要求或目标环境明确时检查。
- HTML-to-PPTX 只有在 `audit-pptx` 报低 text lift / raster-heavy 时，再查看 sibling manifest。

## 验收标准

- 文件可打开，无损坏警告。
- `audit-pptx` 无阻塞问题。
- 关键文字、表格、图表尽量可编辑。
- 页面无明显溢出、重叠或不可读区域。
- `deck.json` 与最终内容一致。

## Report Logic Gate

For decks using `logicPattern`, `slotProfile`, or `slots`, run:

```bash
npm --prefix scripts run audit-deck-json -- <project>/deck.json
```

Acceptance checks:

- Page title is a claim, not a topic label.
- Each logic-heavy slide declares one `logicPattern`.
- Slot text stays within the capacity in `references/template-slot-schema.md`.
- Same-role slots use consistent font size.
- Overflow is fixed by rewriting, splitting, or changing pattern, not by shrinking one text box.
- External template references live under `vendor-local/` or `external-assets/` unless they are cleanly recreated as internal templates.
