# Texts owned by the host page in Word documents

**Problem.** The host page (lazio-innova, issue 470) keeps the data of a project,
such as the name and the VAT number of the applicant. Documents repeat them, or
hold a placeholder until they are known, and somebody has to correct every copy.

**Change.**

- `lib/host-field.ts`: list, insert, update and unlink texts by the tag of their
  content control; `lib/embed-api.ts` exposes them as `document:field-*`, only to
  the save host. A change names the tag _and_ the text it replaces, so what the
  user typed inside a field is never lost by surprise.
- `guards/host-field-button.ts` and `guards/host-context-menu.ts`: "Dato" in the
  Insert tab and "Inserisci dato…" in the text menu, with `hostFields=1`. The code
  of the button is shared with the Gantt one in `guards/host-insert-button.ts`.

**What we learned about v9.**

- `CInlineLevelSdt.SetInnerText` keeps the format of the first run and the cursor
  of the user; `GetAllContentControls()` reaches headers and footers.
- With words selected, `AddContentControl` of the document wraps them:
  `SetInnerText` then takes their place with their format. `asc_AddContentControl`
  does the same but opens an undo step of its own, also inside `StartAction`, so an
  insertion would need two undos.
- After an insertion the cursor is inside the control, and so is what the user
  types next. `MoveCursorOutsideForm(false)` puts it after the control; despite the
  name it works for any inline control.
- An emptied control goes back to a prompt ("Your text here"), which
  `GetInnerText()` returns as if it were text: `IsPlaceHolder()` tells them apart.

**Reverse check.** Without the comparison of the text, the unit case "changes only
the fields still as the host read them" turns red. Without the two
`MoveCursorOutsideForm` calls, the real-editor case "takes the place of the
selected words and never nests" turns red: the second field ends up in the first. With
`asc_AddContentControl` the case "goes after a text written once" turns red.
