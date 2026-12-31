# Pictures owned by the host page in Word documents

**Problem.** The host page (lazio-innova, issue 407) has Gantt charts that users
want in their Word documents, updated when the chart changes, without reloading
the document and losing unsaved text.

**Change.**

- `lib/host-picture.ts`: list, insert and update pictures by the tag of their
  content control. `lib/embed-api.ts` exposes them as `document:picture-*`, only
  to the save host.
- `guards/host-context-menu.ts`: "Inserisci Gantt…" in the text menu with
  `hostGantt=1`.
- `test/e2e/lib/l0.ts`: the collector now also works when the editor sits in a
  parent page of another origin, as it does in production. Before, its init
  script threw there, and errors of the editor frame would not have been seen.

**What we learned about v9.**

- A _picture_ content control is not usable: after a save and a reopen the vendor
  writes attributes on `<w:picture>` that are not in the OOXML schema. A plain
  inline control with a tag round-trips cleanly.
- `asc_AddContentControl` needs an instance of `AscCommon.CContentControlPr`;
  `Asc.CContentControlPr` is not a constructor.
- Changing the runs of the control directly, inside one `StartAction` /
  `FinalizeAction`, leaves the cursor where it was: no need to save and restore it.

- The vendor's "modified" flag stays set after an export, and only its transitions
  are reported. The host therefore believed for good that a saved document held
  unsaved edits. `lib/host-saved-state.ts` compares the position in the edit
  history instead: `asc_onCanUndo` fires on every edit. (First for Word documents only;
  for every format since 2026-12-31-host-saved-all-formats.md.)

**Reverse check** (`test/e2e/host-picture.spec.ts`). Replacing the whole content of
the control instead of its pictures turns "keeps text typed next to the picture"
red. Removing the menu item turns "the Word menu asks the host" red.

## Gantt button in the Insert tab

`guards/host-gantt-button.ts` adds the button next to "Chart". The vendor locks its
buttons through `toolbar.lockToolbar`, partly with explicit lists of buttons, so ours
would be missed: after each call it copies the state of the chart button, and it is
also off while a chart is selected (there the vendor button changes that chart).
**Reverse check**: without that copy the case "the Insert tab has a Gantt button..."
turns red: the button keeps the state it had at boot, which is off.
