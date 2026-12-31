# Saved state told to the host: every format

**Symptom.** A host page saves a spreadsheet, the bytes are stored, yet the host still
treats the file as unsaved until its tab is closed.

**Cause.** The vendor's "modified" flag stays set after an export and only its
transitions are reported. `lib/host-saved-state.ts` made up for it by comparing the
position in the edit history, but `embed-api.ts` used it for `DOCX` only: XLSX and PPTX
never sent `document:changed { modified: false }`.

**Fix.** The comparison now runs after every host save.

- The cell editor exposes its API only as `Asc.editor`, not `window.editor`.
- Its undo event is `asc_onCanUndoChanged`; Word and PowerPoint use `asc_onCanUndo`.
- The saved position is the history point plus its number of items, not an index:
  an undo followed by a different edit lands on the same index.

**Reverse check** (`test/e2e/host-saved.spec.ts`). On the build without the fix the
"a save settles the edits" case for xlsx and the case with an undo are red, the docx
one is green.
