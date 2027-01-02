# 2027-01-02 嵌入模式下的白色菜单

- **需求**：嵌入宿主页面时，页签行与工具栏应与宿主的白色页头连成一体，而不是灰底加圆角白卡片。页面四周、标尺与侧栏保持主题的灰色。
- **实现**：`lib/onlyoffice/guards/chrome.ts`，仅在 `isEmbeddedEditor()` 时注入，且只作用于 `theme-white`；独立打开的编辑器与用户在编辑器里选的其他主题不变。不改 vendor CSS。
- **坑**：用与 vendor 相同的选择器 `:root .theme-white` 不够。守卫注入的 `<style>` 可能早于 `app.css` 加载，同等优先级时后者胜出：`#toolbar` 变白而页签行仍是灰色。因此把类名写两遍提高优先级。单测看不出这一点，只有真实编辑器的计算样式能看出。
- **用例**：`test/unit/embedded-menu.test.ts`、`test/e2e/embedded-menu.spec.ts`（docx / xlsx / pptx）。反向验证：把选择器改回 `:root .theme-white` 后 e2e 三条全红。
