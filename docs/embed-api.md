# iframe Embed API

This project supports embedding into any web application via iframe. The recommended pattern is: **the parent system handles auth, file fetching, and upload; the iframe handles editing only.** Tokens, cookies, and business APIs stay in the parent — the editor never sees them.

A working demo is available at `/embed-demo.html` (includes sha256 logging for debugging).

---

## Embedding the editor

```html
<iframe
  id="documentEditor"
  src="https://your-deployment/editor?embed=1"
  style="width: 100%; height: 720px; border: 0"
></iframe>
```

> The editor lives at `/editor`; the homepage `/` is a static landing page. Older links to `/?embed=1`, `/?src=`, `/?file=` and `/?new=` still work -- `/` redirects them to `/editor` with the same query.

To restrict messages to a specific origin, add `embedOrigin`:

```html
<iframe
  id="documentEditor"
  src="https://your-deployment/editor?embed=1&embedOrigin=https://your-system.example.com"
></iframe>
```

---

## Sending commands

Include an `id` on each command to match it to the response:

```js
const iframe = document.getElementById('documentEditor');
const editorOrigin = 'https://your-deployment';

function sendEditorCommand(type, payload = {}) {
  const id = `${Date.now()}-${Math.random().toString(16).slice(2)}`;
  iframe.contentWindow.postMessage({ id, type, payload }, editorOrigin);
  return id;
}

window.addEventListener('message', (event) => {
  if (event.origin !== editorOrigin) return;
  const { id, type, payload } = event.data || {};
  if (!type?.startsWith('document:')) return;

  switch (type) {
    case 'document:ready':
      console.log('Editor ready');
      break;
    case 'document:opened':
      console.log('Opened', id, payload);
      break;
    case 'document:saved':
      console.log('Saved', payload.fileName, payload.file);
      break;
    case 'document:error':
      console.error('Error', payload.message);
      break;
  }
});
```

---

## Opening a document

### From URL

> **The URL must allow CORS.** The browser -- not a server -- fetches the file,
> so the response needs an `Access-Control-Allow-Origin` header that covers the
> page the editor runs on. Without it the request is blocked before the editor
> sees a single byte, and the same is true of `?src=` and `?file=` on the URL.
> This is the single most common thing to get wrong when integrating: if a file
> opens when you download it by hand but not through the editor, check the
> response headers first. Cross-origin redirects have to keep the header too.
> When you cannot add it (a third-party host, a signed URL, anything behind
> auth), fetch the file in the parent page and pass the bytes with
> `document:open-buffer` instead.

```js
sendEditorCommand('document:open-url', {
  url: 'https://example.com/files/demo.xlsx',
  fileName: 'demo.xlsx',
  readonly: false,
});
```

If the URL requires auth headers, pass `fetchOptions`. For protected files it is preferable to fetch in the parent system and pass the binary:

```js
sendEditorCommand('document:open-url', {
  url: 'https://example.com/api/files/1',
  fileName: 'demo.xlsx',
  fetchOptions: { headers: { Authorization: `Bearer ${token}` } },
});
```

### From a file picker

```js
const input = document.createElement('input');
input.type = 'file';
input.accept = '.xlsx,.xls,.csv,.docx,.doc,.pptx,.ppt';
input.onchange = () => {
  sendEditorCommand('document:open-file', { file: input.files[0], readonly: false });
};
input.click();
```

### From an authenticated fetch (recommended for protected files)

```js
const response = await fetch('/api/files/1', {
  headers: { Authorization: `Bearer ${token}` },
});
const buffer = await response.arrayBuffer();
sendEditorCommand('document:open-buffer', { fileName: 'demo.xlsx', buffer, readonly: false });
```

---

## Read-only mode

Set at open time via the `readonly` field, or toggle at any time:

```js
sendEditorCommand('document:set-readonly', { readonly: true });
```

In read-only mode, editing is disabled and `document:save` returns `document:error`.

---

## Saving and uploading

The save command exports the current document and returns a `File` via `document:saved`. Default format is the open document's own format (a `.docx` saves as DOCX, a `.csv` as CSV, ...); pass `targetExt` to change it.

```js
sendEditorCommand('document:save', { targetExt: 'XLSX' }); // XLSX, DOCX, PPTX, CSV
```

By default the command waits for the editor to return the **edited** file. If it times out, `document:error` is returned — this prevents accidentally uploading the original unchanged file. To opt in to returning the original on timeout:

```js
sendEditorCommand('document:save', { targetExt: 'XLSX', returnOriginalOnTimeout: true });
```

Upload from the parent:

```js
window.addEventListener('message', async (event) => {
  if (event.origin !== editorOrigin) return;
  const { type, payload } = event.data || {};
  if (type !== 'document:saved') return;

  await fetch('/api/files/1', {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}` },
    body: payload.file,
  });
});
```

> **Note:** Do not rely on `file.size` alone to detect changes. `.xlsx` is a zip archive — a minor edit can produce the exact same byte count. The built-in `/embed-demo.html` logs a `sha256` hash on every save for easier debugging.

---

## Query current state

```js
sendEditorCommand('document:get-state');
// Response: { type: 'document:state', payload: { readonly: false, hasDocument: true } }
```

---

## Message reference

| Direction       | Type                        | Description                                     |
| --------------- | --------------------------- | ----------------------------------------------- |
| parent → iframe | `document:open-url`         | Open document from URL                          |
| parent → iframe | `document:open-file`        | Open document from `File` / `Blob`              |
| parent → iframe | `document:open-buffer`      | Open document from `ArrayBuffer` / `Uint8Array` |
| parent → iframe | `document:set-readonly`     | Set read-only or editable                       |
| parent → iframe | `document:save`             | Save and return `File`                          |
| parent → iframe | `document:get-state`        | Query current state                             |
| iframe → parent | `document:ready`            | Editor initialised                              |
| iframe → parent | `document:opened`           | Document opened                                 |
| iframe → parent | `document:readonly-changed` | Read-only state changed                         |
| iframe → parent | `document:saved`            | Save complete, file returned                    |
| iframe → parent | `document:state`            | Current state response                          |
| iframe → parent | `document:error`            | Operation failed                                |

## Host-managed printing (`hostPrint=1`)

Opt-in next to `hostSave=1`. Inside a sandboxed host iframe the vendor print path
cannot work (`print()` needs `allow-modals`, the PDF viewer is blocked in sandboxed
frames, Safari downloads the PDF instead). With `hostPrint=1` every print request
(File > Print, Ctrl+P) is rendered to PDF and posted to the host:

```js
{ type: 'document:print', fileName: 'Name.pdf', buffer: ArrayBuffer }
```

The host prints it (for example a hidden same-origin iframe and `print()`).
`document:ready` reports `hostPrint: true` when the option is active.

## Host-managed downloads (`hostDownload=1`)

Opt-in next to `hostSave=1`. File > Download as / Save as converts inside the
editor and only then saves the file, when the click's user activation has
expired: a download started from a cross-origin sandboxed iframe without it is
dropped by the browser (Safari silently), while the editor still reported the
file as saved. With `hostDownload=1` the finished file is posted to the host:

```js
{ type: 'document:download', fileName: 'Name.pdf', mimeType: 'application/pdf', buffer: ArrayBuffer }
```

The host, which is the top-level page, downloads it. No toast is shown in the
editor. `document:ready` reports `hostDownload: true` when the option is active.

## Host-managed renaming (`hostRename=1`)

Opt-in next to `hostSave=1`. The host owns the document name (for example it
keeps the file in its own storage). With `hostRename=1` the editor's
File > Rename is enabled and, instead of renaming locally, posts the new name
(without extension) to the host:

```js
{ type: 'document:rename-request', payload: { title: 'New name' } }
```

The host stores it and confirms by sending the title back; the same message
also updates the title when the host renamed the document on its own side:

```js
iframe.contentWindow.postMessage({ type: 'document:set-title', payload: { title: 'New name' } }, editorOrigin);
```

`document:set-title` is accepted only from the direct parent at the `hostSave`
origin. `document:ready` reports `hostRename: true` when the option is active.

## Host-managed pictures in Word documents

A host that manages the document (`hostSave=1` with an exact `embedOrigin`) can
place its own drawings, such as a Gantt chart, in the open Word document and
replace them when its data changes. `document:ready` reports `pictures: true`.

| Command                   | Payload                              | What it does                                                                           |
| ------------------------- | ------------------------------------ | -------------------------------------------------------------------------------------- |
| `document:picture-list`   | none                                 | Only reads.                                                                            |
| `document:picture-insert` | `{ tag, images, alt?, at?, after? }` | Inserts at the cursor, at the end (`at: 'end'`) or after the paragraph holding `after` |
| `document:picture-update` | `{ key, tag, images, alt? }`         | Replaces every picture of `key` whose tag differs from `tag`.                          |

Each one is answered by `document:pictures` `{ tags, updated, unsaved }`, or by
`document:error`. `tags` are those in the document now. `unsaved` tells whether,
before the command, there were edits made after the last `document:save` (or
after opening); it is `null` when the editor cannot tell. For Word,
Excel and PowerPoint files `document:changed` follows the same rule: `false` after a
save, `true` at the next edit.

- `tag` is `<key>:<version>`: `key` is `name:id` (letters, digits and dashes, at
  most 40 for the id), `version` is 8 hexadecimal digits. It is stored in the
  DOCX as the tag of a content control, so the link survives saving.
- `images` is a list of `{ src, width, height }`: a PNG data URL and its size in
  CSS pixels (96 per inch). A drawing taller than a page is sent in pieces.
- An update keeps the width the user gave to the picture, unsaved text, text
  typed next to the picture and all the other pictures. It is one undo step. A
  picture the user deleted is not added again.
- The text of `after` must be in exactly one paragraph.
- Read-only documents, other formats and other origins are refused.

With `hostGantt=1` the Insert tab shows a "Gantt" button next to "Chart", and the
right-click menu of the text shows "Inserisci Gantt…"; both send `document:gantt-request` to the host. The host shows its own
list and answers with `document:picture-insert`.

## Host-managed texts in Word documents

The same host can also own short texts, such as the name or the VAT number of a
company, and rewrite them wherever they appear, headers and footers included.
`document:ready` reports `fields: true`.

| Command                 | Payload                                                     | What it does                                                                                                              |
| ----------------------- | ----------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------- |
| `document:field-list`   | none                                                        | Only reads.                                                                                                               |
| `document:field-insert` | `{ tag, text, title?, after? }`                             | Inserts at the cursor, in place of the selected words of one paragraph, or after the only place where `after` is written. |
| `document:field-update` | `{ changes: [{ from: { tag, text }, to: { tag, text } }] }` | Rewrites every field that still has the tag and the text of `from`; `to: null` turns it into plain text.                  |

Each one is answered by `document:fields` `{ fields, updated, unsaved }`, or by
`document:error`. `fields` are the `{ tag, text }` in the document now; `unsaved`
is the same as for pictures.

- `tag` follows the rule of the pictures. `text` is one line, at most 1000
  characters. `title` is the name Word shows on the control.
- The user can type inside a field. Since `from` names the text the host has
  read, a field edited by hand is changed only when the host says so. An emptied
  field is read as an empty text.
- A field keeps the bold, the colour and the font it has. All the changes of a
  command are one undo step, and the cursor stays where it is.

With `hostFields=1` the Insert tab shows a "Dato" button and the right-click menu
of the text shows "Inserisci dato…"; both send `document:field-request` to the
host, which shows its own list and answers with `document:field-insert`.

## Host-managed tables in Word documents

The same host can own tables too, such as a part of a spreadsheet. They are native
Word tables, not pictures nor embedded workbooks. `document:ready` reports
`tables: true`.

| Command                 | Payload                                                      | What it does                                                                                                              |
| ----------------------- | ------------------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------------- |
| `document:table-list`   | none                                                         | Only reads.                                                                                                               |
| `document:table-insert` | `{ tag, table, title?, at?, after? }`                        | Inserts after the paragraph of the cursor, at the end (`at: 'end'`) or after the only paragraph where `after` is written. |
| `document:table-update` | `{ changes: [{ from: { tag, rows }, to: { tag, table } }] }` | Replaces every table that still has the tag and the texts of `from`; `to: null` leaves a plain table.                     |

Each one is answered by `document:tables` `{ tables, updated, unsaved }`, or by
`document:error`. `tables` are the `{ tag, rows }` in the document now; `unsaved` is
the same as for pictures.

- `tag` is `<name>:<id>:<link>:<version>`: `link` and `version` are 8 hexadecimal
  digits, the whole tag at most 64 characters.
- `table` is `{ cells, merges?, headerRows?, widths?, size?, fill?, border? }`.
  `cells` is a full grid, at most 100 rows by 10 columns, of
  `{ text, right?, bold? }`; `merges` lists `{ row, column, rows, columns }`, whose
  covered cells are in the grid, empty. `headerRows` are repeated on each page, in
  bold on `fill`. `widths` are percentages, `size` is in half-points, colours are
  six hexadecimal digits. The font is the one of the document.
- `rows` are the texts of the cells with single spaces. A cell merged across columns
  is one text; merged across rows it is one text, then empty ones.
- The user can type inside a table: one edited by hand is changed only when the host
  names its texts of now. A control whose table was deleted has no `rows` and is
  never filled again.
- A table goes after the table or the control of the cursor, never inside. All the
  changes of a command are one undo step.

With `hostTables=1` the Insert tab shows a "Foglio" button and the right-click menu
of the text shows "Inserisci da un foglio…"; both send `document:table-request` to
the host, which answers with `document:table-insert`.
