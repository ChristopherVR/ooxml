# Host-owned storage

For an existing-file Microsoft Graph provider with a registration-free demo, see
[OneDrive integration](/guide/onedrive) and [testing OneDrive](/guide/onedrive-testing).

Every binding takes a `storage` prop (Angular: input, Vanilla: option) that hands the viewer's file
I/O to the host. It is the `DocumentStorage` contract from `ooxml-core/embedding`, the same one the
Word, Excel and Visio editors accept, and is re-exported as a type from `ooxml-ui/pptx`.

```ts
import type { DocumentStorage } from 'ooxml-ui/pptx';

const storage: DocumentStorage = {
	// Required: File > Save and Save As.
	async save(bytes, { fileName, mimeType, reason }) {
		await uploadToMyServer(fileName, bytes, mimeType);
		// Optional: report the name the document now has.
		return { fileName };
	},
	// Optional, all three together: AutoRecover copies.
	readRecovery: (id) => myRecovery.get(id),
	writeRecovery: (entry) => myRecovery.put(entry),
	clearRecovery: (id) => myRecovery.delete(id),
	// Optional: lets Version History list the kept copies.
	listRecovery: () => myRecovery.list(),
};
```

## Save and Save As

Without `storage` the viewer downloads the saved file. With it, Save and every Save As format
(`.pptx`, `.ppsx`, `.pptm`, `.ppt`) call `storage.save(bytes, meta)` instead:

- `meta.fileName` is the source stem plus the extension of the format written
  (`savedPresentationFileName`), so `report.ppt` saves as `report.pptx`.
- `meta.mimeType` follows the format (`.ppt` is the OLE2 type, `.ppsx` and `.pptm` have their own).
- `meta.reason` is the command that ran: `'save'` for File > Save (the title bar, the backstage
  Save item, the mobile toolbar and Vanilla/Svelte `downloadPptx()`), `'saveAs'` for every Save As
  entry, including Save As > PowerPoint Presentation (.pptx).
- What `save` answers decides where the next Save goes. Reject when the user cancels. Resolve with
  `{ keepOriginal: true }` when you stored a separate copy: the open presentation stays what it was. Any
  other success means that the presentation now is the file you stored, under the returned `fileName` or
  else the name you were given, and a later `'save'` means that file.

A presentation started with File > New belongs to no file. Its saves arrive as `'saveAs'` with the
name `presentation.pptx`, whatever command ran, so do not write them over the file you opened. Undo
does not go back from it to the presentation of a file. Its recovery copy has a key of its own. A
snapshot of it (`getSaveSnapshot()`) carries `keepOriginal: true` for the same reason.

- One successful save gives it a file: the viewer shows the name and later saves arrive as `'save'`
  under it. If you pass that name as `fileName` yourself, your `fileName` and `filePath` apply again.
- After a separate copy or a rejected save it still has no file. Another `fileName` or `filePath`
  alone does not give it one, since you may only be renaming the file it replaced.
- If you store a snapshot yourself, `acknowledgeSave(revision)` says that it is stored: the
  presentation then is a file named `presentation.pptx`, and later snapshots carry no `keepOriginal`.
- Where the content is a prop, handing back the bytes you got from the viewer
  (`onContentChange={setContent}`) is not another document. In Vanilla `loadFile(bytes)` always
  opens another document.
- `getContent()`, the content change event and the autosave event deliver the slides on screen,
  after New those of the new presentation, and their payload does not say so. Do not write them
  over the file you opened; use `storage` or `getSaveSnapshot()`, which tell the two apart.
- A host that opens New itself (`onNewFile`) meets none of this.
- In a collaboration session New does nothing but show a notice, because the new slides would
  replace those of everyone.

A failed save (the host's `save()` rejected, or serialising failed) is reported the same way in
all five bindings: the binding's `error` event (`onError`, `@error`, `(error)`, `onerror`) receives
`Save failed: <reason>`, the user sees the "Save failed" notice in the viewer's notice stack, and
the AutoRecover copy is kept (it is only discarded after a save succeeds and Options > Save asks
for it). The save methods resolve rather than reject.

The bytes are the same ones `getContent()` returns, so a password-protected deck is handed over
encrypted.

## Recovery copies

Recovery autosave (the `autosave` and `autosaveIntervalMs` props, keyed by `filePath`) normally
writes to the library's own IndexedDB database. When `storage` provides `readRecovery`,
`writeRecovery` and `clearRecovery`, every recovery path uses them instead: the autosave writer,
the recovery prompt shown on load (and its Discard), the cleanup after a successful save, Version
History, File > Open > Recent, Account > Storage & Privacy and `restoreSessionDeck(storage)`. The
entry id is the `filePath` key; `savedAt` is a millisecond timestamp. A storage that provides only
some of the three methods is ignored for recovery, and IndexedDB stays in use.

Listing (Recent, Account usage, Version History) needs `listRecovery`; without it those lists are
empty. The housekeeping of Options > Save ("Delete cached files", "clear cache on close" and the
"cache retention" sweep) clears the host's copies only when it provides `listRecovery`. Without it
the viewer leaves the host's copies alone, and retention is the host's job.

While a presentation is still loading, the viewer sends no partial presentation to these
methods. The [tab's early edits](/react/props#session-restore) are available only for a
locally remembered deck opened without `storage`. A host's Recent files stay in its own store.

## Live changes

A storage with `live` tells the viewer when somebody else stored the open file. The OneDrive provider
has it with `createOneDriveFileProvider({ live: true })`; your own storage can implement
`DocumentStorage.live`. Without it nothing on this page changes.

- What others store appears on the slides as changes: the selection, the slide on screen, the zoom and
  the undo steps stay, and undo never takes back what others wrote. Nothing changes while a text box is
  edited, a picture is cropped, something is dragged or a menu or dialog is open.
- A slide show goes on while the slides change. **Keep Slides Updated** (Slide Show tab, Set Up Slide
  Show and Presenter View) is the setting: with it, a change appears as soon as no effect or transition
  runs. Without it, and for a change that would take the slide on screen away, change its effects or
  stop its media, the toolbar and Presenter View offer Update Slides. The audience window follows the
  presenter. The setting is `advanced.slideShowKeepUpdated`, on by default; a value for it in
  `customization.options.defaults` or `customization.options.locked` chooses for your users.
- The edits made in the viewer are stored by themselves through `storage.save()`, with
  `meta.isAutomatic: true`. Such a save never asks. When you and somebody else changed the same thing, a
  bar under the ribbon says so and File > Save lets the user choose. When the file is locked, the edits
  stay in the viewer, unsaved, and are stored later.
- A read-only presentation, a signed one and one that would be saved in another format (`.ppt`) show the
  changes of others but are not stored by themselves. A password-protected or a shared presentation (a
  collaboration session) has no live changes.
- Your `storage` holds the presentation you passed. A new one, and one the user picks with File > Open
  from the device or from Recent, is another presentation: it has no live changes and is never stored by
  itself until the user's own File > Save has put it in your storage. A recovery copy has none either;
  File > Save stores it as a separate copy.
- Set the storage of the next file together with its content. A storage that replaces another one while
  a presentation is open is not followed, and nothing is stored in it by itself, until its content is
  loaded or File > Save has stored the presentation there. Setting the former storage again continues
  its live changes.
- The AutoSave switch of the title bar turns them on and off together with recovery copies. It is one
  preference of the user, on by default. `autosave: false` only forbids recovery copies: live changes
  still run and the switch still works. `setLiveEnabled(isEnabled)` on the viewer does the same as the
  switch.
- The live status event (`onLiveStatus`, `@live-status`, `(liveStatus)`, `onlivestatus`) receives a
  `LiveStatus` each time the state changes. The type is exported by every package.

## No `file-command` event

The Word, Excel and Visio elements announce a cancelable `file-command` event before Save, Open
and New. The PowerPoint bindings have no such event: to take over saving, pass `storage`; to take
over File > Open and File > New, use `onOpenFile` and `onNewFile` (Vue and Angular: the inputs of
those names; Svelte: `onopenfile` and `onnewfile`). `onNewFile` gets the id of the template that
was picked, and `backstagePresentationBytes(id)` from `ooxml-ui/pptx` makes its presentation, for
you to open as a document of its own. The open presentation is not touched.
