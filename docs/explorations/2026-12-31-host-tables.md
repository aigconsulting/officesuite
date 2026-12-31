# Tables of the host page in a Word document

**Need.** A host shows a part of one of its spreadsheets in a Word document and
keeps it up to date, as it does with its pictures and texts.

**Change.**

- `lib/host-table.ts`: list, insert, update and unlink native tables by the tag of a
  block content control. `lib/embed-api.ts` exposes them as `document:table-*`, only
  to the save host.
- `guards/host-table-button.ts` and `guards/host-context-menu.ts`: "Foglio" in the
  Insert tab and "Inserisci da un foglio…" in the text menu, with `hostTables=1`.

**What we learned about v9.**

- `AscBuilder.Api` has static methods (`CreateTable(columns, rows)`,
  `CreateBlockLvlSdt()`); its tables enter the document through their inner object
  (`.Table`, `.Sdt`) and `Internal_Content_Add`, inside one action.
- `MergeCells` moves the cells at the right of the merge, in every row it covers:
  merging from the last column keeps the positions valid.
- After the table of the cursor is taken out, the cursor stays in a table that is no
  longer in the document and what the user types is lost: it is moved first.
- A new block control starts with an empty paragraph, removed once the table is in.

**Reverse check** (`test/e2e/host-table.spec.ts`). Without moving the cursor, "the
cursor inside a replaced table stays in the document" turns red. Without the
paragraph below the new table, "goes after the table or the paragraph of the cursor,
never inside" turns red; merging from the first column does the same.
