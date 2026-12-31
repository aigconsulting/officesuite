# 2026-12-31 演示文稿状态栏的默认语言

- **现象**：没有选中文字时，演示文稿状态栏恒为 "English – United States"，哪怕全文都是意大利语。
- **根因**：`CPresentation.GetDefaultLanguage()` 只读 `defaultTextStyle.levels[9]`（即 `defPPr`），而 x2t 打开 PPTX 时不交出这一级；`levels[0]`（`lvl1pPr`）会交出来，新建文本框继承的也是它。
- **修复**：`lib/onlyoffice/guards/slide-language.ts`。第十级没有语言时取第一级；用户在状态栏里选的语言写进第十级，因此仍然优先。文件里什么都没写时照旧是英语。
- **用例**：`test/unit/slide-language.test.ts`、`test/e2e/slide-language.spec.ts`。
