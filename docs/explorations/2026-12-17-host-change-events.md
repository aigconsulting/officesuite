# Host change events for the embed save host

**Problem.** The host page that embeds the editor with `hostSave=1`
(lazio-innova) had no way to know whether the open document really held
unsaved edits. It assumed it did from the moment the document opened, so it
showed a "leave page?" prompt and a confirmation when switching views, even
when the user had only looked at the document.

**Change.**

- `lib/unsaved-guard.ts` now exposes `onDirtyChange(listener)`. Listeners hear
  only real transitions of the unsaved flag: edit, save, and another document
  taking over. The flag itself and the `beforeunload` behaviour are unchanged.
- `lib/embed-api.ts`: when a save host is configured, the bridge forwards each
  transition as `document:changed` `{ modified }`. It also advertises
  `changeEvents: true` in `document:ready`, so hosts that predate the event can
  keep their old behaviour.

**Reverse check.** With the subscription removed from `initEmbedApi`, the new
`embed-api` test ("advertises change events and reports dirty transitions…")
goes red. With it restored, it is green again.
