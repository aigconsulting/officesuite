# Host selection adapter: WASM 9.3
Official agent skills consulted at ONLYOFFICE/agent-skills@e6a51158467dfe1e330a7a69e238982cb9e612b1: doceditor, doceditor-integration, doceditor-plugins. The latter targets 10.0 and explicitly warns against internal SDK methods; this fork already uses those internal methods because the standard plugin runtime is not established for its offline build. This adapter is therefore experimental, not official Automation API or a supported plugin. No Document Server, paid license, eval, dynamic scripts or macros.

Opt-in hostSave=1, exact HTTPS embedOrigin and direct parent source. Only DOCX/PPTX text selections. document:selection-read returns bounded plain text; document:selection-replace takes expected and replacement strings and rejects changed selected text. The response is document:selection-dispatched, not proof of mutation or persistence. Parent must ask the user to confirm; inspect visually and use native Save. Identical text at a different location is not distinguishable; user must keep selection unchanged. XLSX uses a separate cell adapter. Unit tests use fake SDK; verify both formats with real browser before use beyond synthetic data.

## 2026-12-17 · Lazio Innova

On the deployed build, the DOCX menu and proposal worked but confirmation threw `this.ReplaceTextSmart is not a function`. On PPTX the highlighted title was classified as non-text. This revision uses the exported asc_PasteHtmlAsText entry point with escaped text, fixed line breaks and completion callbacks and checks a second native text read when slide bounds are ambiguous. It never retries after dispatch.

Pending live checks after deployment: select a substring in Word and a slide title, attach via context menu and toolbar, confirm once, inspect surrounding text, save and reopen. A selected shape without highlighted text must not be attached. Also repeat with a changed selection and a read-only file. Do not count dispatch as persistence.

### Follow-up on the deployed #13 build

DOCX returned Replacement unavailable. PPTX selection was read via the chat action. When asc_PasteHtmlAsText is absent, use pluginMethod_InputText for a single literal line after the same validation and re-read. Reject multiline and tab input on this path. No second attempt on error. A dispatch alone is not proof of a change. Check the visible text, save, reopen and check again.
