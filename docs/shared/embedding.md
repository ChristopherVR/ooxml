# Embedding the editors

This guide is for hosts that put an Office editor inside their own application: what to set, what
the editor emits, and which side owns each decision. The contract is shared: the types live in
`ooxml-core/embedding` (DOM-free) and `ooxml-ui` mounts regions and menus. Each product's own
`api.md` (for PowerPoint, `docs/pptx/guide/customization.md`) has the exact field list; this
page is the map across products.

## What do you want to control?

| You want to                                            | Word                         | Excel                        | PowerPoint                                                 | Visio                            |
| ------------------------------------------------------ | ---------------------------- | ---------------------------- | ---------------------------------------------------------- | -------------------------------- |
| Take features away (print, export, copy, ...)          | `customization.capabilities` | `customization.capabilities` | `customization.capabilities`                               | `customization.capabilities`     |
| Make the document read-only                            | `readOnly`                   | `readOnly`                   | `readOnly` (plus `canEdit` or `editable` to allow editing) | `readOnly` (or `canEdit: false`) |
| Add a File tab page                                    | `backstage.extraPages`       | `backstage.extraPages`       | `backstage.extraPages`                                     | `backstage.extraPages`           |
| Add right-click commands                               | `contextMenu.extraCommands`  | `contextMenu.extraCommands`  | `contextMenu.extraElementCommands`, `extraCanvasCommands`  | `contextMenu.extraCommands`      |
| Replace a pane, dialog body or File page               | not offered                  | not offered                  | `customization.regions`                                    | not offered                      |
| Hide ribbon tabs, the File tab and backstage included  | `ribbon.hiddenTabs`          | `ribbon.hiddenTabs`          | `ribbon.hiddenTabs`                                        | `ribbon.hiddenTabs`              |
| Hide individual ribbon controls                        | `hiddenActions`              | `hiddenActions`              | `customization.ribbon.*`, `hiddenActions`                  | `hiddenActions`                  |
| Add your own ribbon tab                                | `ribbonAddIns`               | `ribbonAddIns`               | `ribbonAddIns`                                             | `ribbonAddIns`                   |
| Own where files are saved and opened                   | `storage`, `file-command`    | `storage`, `file-command`    | `storage`, `onOpenFile`                                    | `storage`, `file-command`        |
| Supply data for Excel links and connections            | not offered                  | `customization.dataSources`  | not offered                                                | not offered                      |
| Block macros in files from the internet                | `activeContent.fileOrigin`   | `activeContent.fileOrigin`   | `customization.activeContent.fileOrigin`                   | `activeContent.fileOrigin`       |
| Share a live document                                  | `collaboration`              | `collaboration`              | `collaboration`                                            | `collaboration`                  |
| Let your own assistant read and edit the open document | live tools                   | live tools                   | live tools                                                 | live tools                       |
| Compose only some parts of the UI                      | building blocks              | building blocks              | building blocks                                            | building blocks                  |

Teams (`<teams-app>`) is a workspace, not a document editor: it has no `customization`, capabilities
or ribbon. It is configured through its server configuration and the `createTeamsClient` store (see
`docs/teams/dev/area.md`); only collaboration roles and theming concern it.

Every binding forwards `customization` as one prop (React, Vue, Solid, Svelte), one input (Angular)
or an option (vanilla). The object is applied when its identity changes, so keep it stable (memoise
it); `null` restores the defaults.

## Capabilities

`customization.capabilities` is one switch per capability. `false` removes every UI path to it
(ribbon controls, File tab pages, menu entries, shortcuts, Tell me); `true` or an omitted key leaves
the editor's own rules in charge. A product honours a subset of the shared ids
(`EDITOR_CAPABILITY_IDS`), and its capability type is a narrow union, so naming an id the product does
not have is a compile error.

| Id         | Word | Excel | PowerPoint | Visio | Removes                                   |
| ---------- | ---- | ----- | ---------- | ----- | ----------------------------------------- |
| `edit`     | yes  | yes   | yes        | yes   | Editing: the document opens read-only     |
| `export`   | yes  | yes   | yes        | yes   | Save As, Export, Download                 |
| `print`    | yes  | yes   | yes        | yes   | Print commands and Ctrl+P                 |
| `share`    | yes  | yes   | yes        | yes   | Share pages and buttons                   |
| `copy`     | yes  | yes   | yes        | yes   | Copy, Cut and their shortcuts             |
| `comment`  | yes  | yes   | yes        | yes   | Adding and editing comments               |
| `review`   | yes  | no    | no         | no    | Tracked changes: tracking, accept, reject |
| `find`     | yes  | yes   | no         | yes   | Find and Replace                          |
| `open`     | yes  | yes   | no         | yes   | New and Open                              |
| `save`     | yes  | yes   | no         | yes   | Save                                      |
| `settings` | yes  | yes   | no         | yes   | File > Options and Customize Ribbon       |
| `present`  | no   | no    | yes        | no    | PowerPoint only: the Slide Show tab, F5   |

`copy: false` covers every way content leaves the document, not only the commands: the browser's
copy and cut from any field that shows document content (Word's body and stories, Excel's formula
bar and dialogs, Visio's shape text, notes and data fields) and dragging a selection out to another
application. A drag inside the document still moves text, and in Word pictures and other inline
objects, where the editor supports it, without putting the text or the picture on the drag. Copy
and Cut then do nothing at all; in Excel there is no in-workbook clipboard either, so Paste only
takes what the system clipboard already held. Search
boxes, the find bar and the host's own File tab pages (`backstage.extraPages`) keep their clipboard.

`hiddenActions` keeps working beside capabilities; the two are unioned. A hidden command also stays
out of the ribbon search (Tell me) and of Customize Ribbon, and its action refuses to run if
something still calls it.

`edit: false` and `readOnly` are different. `readOnly` is a prop the host can flip at any time,
mirrored by `readonly-change` in Word and Excel. `edit: false` is a policy ceiling of its own: it
holds editing off whatever `readOnly` says, none of the locks lifts another, and it never shows up as
`hostReadOnly`, so a parent that mirrors that field never writes the capability back. See
[Read-only and roles](#read-only-and-roles).

Capabilities are UI policy, not document protection. A user with the browser's developer tools still
has the bytes you handed the editor; if a document must not be copied or exported, do not send it to
the browser.

```ts
import type { WordCustomization } from 'ooxml-ui/docx';

editor.customization = {
	capabilities: { print: false, export: false, copy: false },
} satisfies WordCustomization;
```

## Hiding ribbon tabs and the File tab

`customization.ribbon.hiddenTabs` removes native ribbon tabs, contextual tabs included. The field
is the same in every product, but each product's tab ids are its own and typed per product, so a
misspelt or foreign id is a compile error. `'file'` (the File tab) is the one id they all share.

| Product    | Id type                                    | Ids                                                                      |
| ---------- | ------------------------------------------ | ------------------------------------------------------------------------ |
| Word       | `WordRibbonTabId`                          | `WORD_RIBBON_TAB_IDS` (`ooxml-core/docx/ui`), kebab-case: `chart-design` |
| Excel      | `ExcelRibbonTabId`                         | `EXCEL_RIBBON_TAB_IDS` (`ooxml-core/xlsx/ui`), kebab-case: `page-layout` |
| Visio      | `VisioRibbonTabId`                         | `VISIO_RIBBON_TAB_IDS` (`ooxml-core/visio/ui`), kebab-case: `org-chart`  |
| PowerPoint | `ToolbarTabId` and `RibbonContextualTabId` | camelCase contextual ids: `chartDesign` (see the PowerPoint guide)       |

In Word, Excel and Visio, `'file'` removes the File tab and the backstage behind it, for hosts that
own document management themselves (PowerPoint's File tab is described in its customisation guide):

- The File button goes at every width, with its key tip; Alt, F and the other routes that open the
  backstage (the status bar's compatibility notes, Excel's Info, Save As and Options commands,
  Visio's `openBackstage()`) do nothing. Options and Customize Ribbon live in the backstage, so
  they go too.
- The signature badge and the signature message bar stay, because the verification state is
  security information, but they become plain text: no View signatures action, nothing to click.
  They become interactive again when File comes back.
- Saving keeps working: Quick Access Save, `storage` and the `file-command` event in all three,
  Ctrl+S and Ctrl+P in Word and Excel, Ctrl+O in Excel, unless a capability removes them. Visio has
  no Ctrl+S, Ctrl+O or Ctrl+P shortcut.
- Hiding File while the backstage is open closes it and returns focus to the ribbon. Each editor
  instance applies its own object at runtime; omitting the field keeps the default chrome.

Any other id hides that tab. When the selected tab is hidden, the first remaining tab is selected,
and Tell me leaves out commands whose only ribbon home is a hidden tab (a command that is also on a
visible tab stays). Host tabs (`ribbonAddIns`) are not affected.

```ts
editor.customization = { ribbon: { hiddenTabs: ['file'] } } satisfies WordCustomization;
```

PowerPoint's `ribbon` section also takes `hiddenGroups` and `hiddenButtons`; Word, Excel and
Visio hide individual controls through `hiddenActions`.

### Ribbon command IDs

Word's `hiddenActions: ['add-comment']` hides both Insert > Comment and Review > Add comment.
Use `insert-column-break` for Layout > Breaks and `header-footer-link` for the Header & Footer
contextual tab. Use `online-video` to hide the disabled Word Insert > Media command.

Excel retains `insert.note` for Review > Notes > New Note. Use `sparkline` in `ribbon.hiddenTabs`
to hide the new Sparkline contextual tab. The existing `sparkline.*` and
`pivot.*` commands are available from their contextual tabs. `review.show-comments` controls
the Comments pane and can hide both the Review command and the header toggle.

## Host File tab pages

`backstage.extraPages` adds pages to the File tab, after the built-in pages of their group. A page is
`{ id, label, group?, order?, render }`: `group: 'footer'` places it next to Account and Options,
`order` sorts host pages within a group, and an empty or repeated `id` is ignored. `label` is shown as
given, so localise it yourself. The body is a host region (`backstage.host.<id>`) and `render` takes
either form of a region renderer:

- a mount function `(container, context) => void | cleanup | { update, destroy }`, or
- a custom element, as its tag name or `{ element, properties }`. The editor creates it, assigns
  `properties` once and keeps its `context` property current.

The page mounts the first time it is shown and is torn down when the page is removed or the editor
disconnects. `context` carries `region`, `locale`, `canEdit` and `close()`, plus product fields (Word
`editor`, `fileName`; Excel `editor`, `fileName`, `activeSheet`; Visio `viewer`, `pageIndex`,
`pageCount`).

```ts
const editor = document.querySelector('xlsx-editor')!;
editor.customization = {
	backstage: {
		extraPages: [
			{
				id: 'policies',
				label: 'Policies',
				render: (container, { fileName, close }) => {
					container.innerHTML = `<h2>${fileName}</h2><button id="ok">Done</button>`;
					container.querySelector('#ok')!.addEventListener('click', close);
				},
			},
		],
	},
};
```

PowerPoint also has `addBackstagePage(page)` and `removeBackstagePage(id)` on the viewer handle.

## Host context-menu commands

`contextMenu` adds commands to the right-click menus. A command is
`{ id, label, icon?, group?, when?, disabled?, onSelect }`: `group` is `top` (default, above the
built-in entries) or `bottom`; `when` hides it, `disabled` greys it out (a boolean or a predicate),
and `onSelect` runs after the menu closes with an immutable snapshot of what the menu was opened on.
Host ids cannot collide with built-in entries, a repeated id keeps the first, and menu separators are
repaired around the commands. Labels are shown as given.

| Product    | Field                                                     | Menus                                      | `onSelect` context                                            |
| ---------- | --------------------------------------------------------- | ------------------------------------------ | ------------------------------------------------------------- |
| Word       | `contextMenu.extraCommands`                               | The document menu                          | `selectedText`, `from`, `to`, `readOnly`, `inTable`, `onLink` |
| Excel      | `contextMenu.extraCommands`                               | Cell, row header, column header, sheet tab | `menu`, `sheet`, `sheetName`, `ref`, `active`, `readOnly`     |
| PowerPoint | `contextMenu.extraElementCommands`, `extraCanvasCommands` | Element menu, empty-canvas menu            | `{ slideIndex, elementIds }` and `{ slideIndex }`             |
| Visio      | `contextMenu.extraCommands`                               | Shape and page menus                       | `target`, `pageIndex`, `pageId`, `shapes`                     |

Use `when` to offer a command in some menus only, for example in Excel:

```ts
editor.customization = {
	contextMenu: {
		extraCommands: [
			{
				id: 'send',
				label: 'Send range',
				when: ({ menu }) => menu === 'cell',
				onSelect: ({ sheetName, ref }) => send(sheetName, ref),
			},
		],
	},
};
```

## Regions

A region is a place in the layout that the host fills with its own UI: the editor keeps the frame
(size, resize handle, collapse state, dialog backdrop and close button) and hands over an empty
container. The renderer forms are the same as for File tab pages.

**Only PowerPoint offers regions today.** `customization.regions` replaces the inspector, slide rail,
notes, status bar, the bodies of the Options, Share, Broadcast and Print dialogs, and each File tab
page (`backstage.<page>`); hiding wins over replacing. Word, Excel and Visio do not support region
replacement: their panes and dialogs can be hidden through capabilities and `hiddenActions`, and you
can add File tab pages, ribbon tabs and menu commands, but you cannot swap a built-in body.

```ts
viewer.setCustomization({ regions: { 'dialog.options': 'acme-settings' } });
```

Mounting a React, Vue or Angular component into a region is covered in the PowerPoint guide
(`docs/pptx/guide/customization.md`, "Mounting a framework component").

## Macros and controls in files

Every editor opens a file with macros under a message bar and runs nothing until the user selects
Enable Content, for the open document only. `customization.activeContent` is the same section in all
four products. It only narrows what is allowed: no value enables macros, and the `disable-macros`
attribute overrides it.

| Field          | Values                                  | Effect                                                                                                                                 |
| -------------- | --------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------- |
| `fileOrigin`   | `'internet'`, `'local'` or unset        | `'internet'` treats the file as Office treats one with the Mark of the Web: the bar is red, has no Enable Content, and nothing can run |
| `linkedMacros` | `true` (default), `false`               | `false` keeps buttons whose macro is in another workbook inert. Otherwise the spreadsheet editor can open that workbook, see below     |
| `activeX`      | `'user'` (default), `'off'`, `'prompt'` | Reserved for ActiveX controls, which no editor runs yet: they are shown as pictures                                                    |

A browser cannot see where a file came from, so only the host can say so. Set the section before
loading the file. Marking a file `'internet'` after its macros were enabled ends that consent and
stops a macro at its next step in the document. A value the
editors do not know counts as the strictest one.

```ts
editor.customization = { activeContent: { fileOrigin: 'internet' } };
await editor.load(attachment, 'Invoice.xlsm');
```

### Macros in a linked workbook

In Excel a button, picture, shape or chart can be assigned a macro of another workbook. The
spreadsheet editor runs it in these steps:

1. The user clicks the object. A dialog names the macro, the workbook and the full link address.
   Nothing is requested before the user selects Open.
2. The file comes from `dataSources.linkedWorkbooks.resolve` with `purpose: 'macro'`. Without that
   provider the user picks the file, which must have the name the link has. A provider can return
   `origin: 'internet'` with the file to block its macros.
3. The linked workbook gets a message bar of its own, which names the file. Its macros run only after
   Enable Content on that bar, and only from the bytes that were read then. Enabling it never
   enables the macros of the open workbook, or the reverse.
4. Another click runs the macro on the open workbook. The linked workbook itself is not shown and
   cannot be changed.

Event handlers of the open workbook run for the macro's changes only while its own macros are
enabled, and `Application.EnableEvents` applies to both workbooks. At most four linked workbooks are
open at a time. A linked workbook with the name of the open one is refused, as in Excel. A linked
workbook cannot open further ones. All of them are released when the workbook is closed or replaced,
becomes read-only or shared, or when the host turns macros or linked macros off. A macro that this
cuts off no longer keeps `Application.EnableEvents` off.

One macro runs at a time, in the open workbook or a linked one. A click on another button meanwhile
says that its macro cannot run, and Enable Content on another bar takes effect when the macro has
ended. File > Close, saves, exports and the host's `save()` and `saveBytes()` wait for the macro, also
while it waits for an answer to its message box.

## Add-in ribbon tabs

`ribbonAddIns` adds tabs after the product's own, as an Office add-in does. The descriptor
(`RibbonAddInTab` from `ooxml-core/ribbon`, re-exported by `ooxml-ui` and the framework packages) is
plain data, so one tab works in every product. A tab is `{ id, label, keytip?, groups }`, a group is
`{ label, commands }`, and a command is `{ id, label, icon?, size?, title?, disabled?, items?, run? }`.

A chosen command runs its `run` callback and then dispatches a bubbling `office-ribbon-add-in` event
with `detail: { tab, command }`, so one listener hears every host command. A tab that reuses a
built-in tab id, or has an empty or repeated id, is left out. Leaving the prop out keeps the current
tabs; an empty array removes them. Passing an equal descriptor again keeps the controls and only
replaces the callbacks.

```tsx
const tabs: RibbonAddInTab[] = [
	{
		id: 'reports',
		label: 'Reports',
		groups: [{ label: 'Export', commands: [{ id: 'run', label: 'Run', run: () => runReport() }] }],
	},
];

<DocxEditor ribbonAddIns={tabs} />;
```

PowerPoint's ribbon has no drop-down for host commands (a command with `items` is drawn as its
items), and host tabs show in the desktop ribbon only. `hiddenActions` does not apply to host tabs.

## Office files inside a document

Word, Excel and PowerPoint show the Office files embedded in a document. Insert > Object creates a
new one (a worksheet, a presentation, a document or a Visio drawing) or embeds a file. A page has
no other program to start, so your page supplies the editor. The editor element raises the
cancelable `file-command` event with `command: 'openEmbeddedDocument'` when a new object is
inserted, when an object is double-clicked and for Edit Object. The event bubbles out of shadow
roots, also from PowerPoint, which has no other file command. Its detail
(`OpenEmbeddedDocumentDetail` in `ooxml-core/embedding`):

| Field      | Meaning                                                                                         |
| ---------- | ----------------------------------------------------------------------------------------------- |
| `path`     | The part that holds the file, such as `word/embeddings/object1.xlsx`                            |
| `fileName` | Its name with the extension of its format (`.xlsx`, `.pptx`, `.docx` or `.vsdx`)                |
| `bytes`    | A copy of the file                                                                              |
| `update`   | Stores the file your editor saves; absent when the document is read-only, protected or a viewer |

```js
page.addEventListener('file-command', (event) => {
	if (event.detail.command !== 'openEmbeddedDocument') return;
	event.preventDefault();
	const { bytes, fileName, update } = event.detail;
	openInMyEditor({ bytes, fileName, onSave: update });
});
```

Each `update(bytes)` replaces the file and its picture as one undo step. It rejects, with a message
to show, when the object was deleted or changed meanwhile or when the bytes are not a file of the
same format without macros, up to 32 MB. PowerPoint looks for the object on the current slide only,
so open your editor over the deck: after a change of slide, `update` rejects. If nothing calls `preventDefault()`, the editor says that
the page has no editor for the object and offers to save a copy.

The file comes from the document, so treat it as untrusted: open it as you open any other file. It
can hold objects of its own, which raise the same event from the editor you open it in; the Office
app of this repository stops at three levels.

## Host-owned storage

Every document editor accepts a `storage` (a property of the element, a prop or input of each
binding): the `DocumentStorage` contract from `ooxml-core/embedding`. Only `save` is required.

```ts
import type { DocumentStorage } from 'ooxml-core/embedding';

const storage: DocumentStorage = {
	async save(bytes, { fileName, mimeType, reason }) {
		await fetch(`/files/${encodeURIComponent(fileName)}`, {
			method: 'PUT',
			headers: { 'content-type': mimeType },
			body: bytes,
		});
		return { fileName }; // optional: the name the document now has
	},
	open: () => myDrive.pick(), // optional: { bytes, fileName }, or undefined when canceled
};
```

- **Save.** File > Save, Save As and Ctrl+S call `storage.save(bytes, { fileName, mimeType, reason })`
  instead of downloading, with `reason` `'save'` or `'saveAs'`. When it resolves the document is
  marked saved, and a returned `{ fileName }` renames it.
- **What `save` answers** decides where the next Save goes. Reject when the user cancels. Resolve with
  `{ keepOriginal: true }` when you stored a separate copy: the open document stays what it was. Any
  other success means that the document now is the file you stored, under the returned `fileName` or
  else the name you were given, and a later `'save'` means that file.
- **New.** A document started with File > New has no file yet: its first save has `reason: 'saveAs'`,
  so a host never writes it over the file that was open before. New leaves a shared room.
- **Open.** File > Open calls `storage.open()` when it exists; without it the browser file picker is
  used.
- **Recovery.** `readRecovery`, `writeRecovery` and `clearRecovery` replace the library's IndexedDB
  AutoRecover copies when the host supplies all three. Word, Excel and Visio use the opened file
  name as the recovery ID. Readers turn on recovery and choose its interval in File > Options > Save.
  In PowerPoint, `listRecovery` is optional and makes host copies visible in Recent, Version History
  and the retention sweep.
- **Concurrency.** A second Save while one is pending is ignored, not queued. If the user edits while
  the host save runs, the document stays dirty, since the saved bytes do not contain the edit.
- **Failure.** A rejected `save` surfaces as the product's error event (`document-error` in Word and
  Visio, `workbook-error` in Excel, `error` in PowerPoint) and the document stays dirty.
- **`file-command`.** Word, Excel and Visio raise a cancelable `file-command` event before Save, Open
  and New (Word and Excel also before the exports and Print). It fires first: `preventDefault()`
  (in Visio's `events` map, return `false`) handles the command yourself and `storage` is not called.
  PowerPoint has no `file-command`: use `storage` for saving and `onOpenFile` for File > Open.

Exports and Print still use the browser. The per-product notes are in each `api.md` and in
`docs/pptx/guide/host-owned-storage.md`.

## Read-only and roles

Two things decide whether a user can change a document, and they are deliberately separate.

- **The host's permission: `readOnly`.** Every full editor and viewer element and its framework
  bindings take `readOnly` (boolean, default `false`). `true` makes the document read-only; `false`
  is the same as not setting it. Word and Excel also emit `readonly-change` when it flips.
- **The collaboration role: `CollaborationOptions.user.role`** (`src/core/collab/identity.ts`, see
  `docs/shared/collab.md`). A `viewer` role makes the editor read-only for as long as the session is
  joined, and edits from a `viewer` are never published.

There is no separate role prop. Both restrictions apply together: the editor is writable only when
the host allows it and the role allows it. In every product the role lock is tracked apart from the host
switch, and the effective value drives the UI and `readonly-change`. Turning `readOnly` off never lifts a `viewer` role, and
leaving the room restores whatever the host last set.

| Product    | Prop                                                               | Inverse alias (kept)                             |
| ---------- | ------------------------------------------------------------------ | ------------------------------------------------ |
| Word       | `readOnly`                                                         | none                                             |
| Excel      | `readOnly`                                                         | none                                             |
| Visio      | `readOnly`                                                         | `canEdit` (`canEdit: false` is `readOnly: true`) |
| PowerPoint | `readOnly` (`editable` in Svelte and vanilla, `canEdit` elsewhere) | the edit switch                                  |

If both spellings are set, **`readOnly: true` wins**: a deck or drawing is editable only when the
edit switch allows it and `readOnly` is not `true`. Setting `readOnly: false` does not grant edit
permission by itself. PowerPoint's edit switch defaults to off, so a PowerPoint host still passes
`canEdit` (or `editable`) to allow editing, and uses `readOnly` to take it away again, for example
per user.

Building blocks (the individual toolbar, canvas and pane elements) keep `canEdit`, read-only unless
it is `true`; they are not full editors and take no `readOnly`.

`customization.capabilities.edit` in PowerPoint is a third, independent restriction (a host policy
ceiling); like the role, it can only take editing away.

### Mirroring `readOnly` from the editor

Word and Excel emit `readonly-change` whenever read-only changes: the user toggled Editing or
Viewing, the host changed `readOnly`, or a collaboration role was joined or left. The detail is
`{ readOnly, locked, hostReadOnly }`:

- `readOnly` is the effective value (the host's switch or a `viewer` role).
- `locked` is true while a `viewer` role holds the editor read-only.
- `hostReadOnly` is the host's own switch.

A parent that keeps `readOnly` in its own state must store `hostReadOnly`, never `readOnly`;
otherwise a role lock would be written into the host's setting and leaving the room would not
restore it. The two-way channels do this for you: Angular's `[(readOnly)]` (`readOnlyChange`) and
Vue's `v-model:readOnly` (`update:readOnly`) carry the host switch only and stay quiet when only a
role lock changed. The callbacks (`onReadOnlyChange`, Vue's `readonly-change`) receive the
effective value first and the detail second. Word's `readonly-change` detail was a boolean before
and is now this object. Visio and PowerPoint have no read-only change event, so nothing there can
write a role lock back.

## Collaboration

Every editor takes the same `collaboration` property (`CollaborationOptions`: `roomId`, `serverUrl`,
`provider`, `webrtc`, `session`, `user` with `name`, `color`, `avatar` and `role`, and `intent`) and
reports the same `collaboration-change` state, so a host integrates it once. A `viewer` role makes the
editor read-only (see above) and is advisory on the client: a server must enforce permissions. What
merges concurrently differs per product. See `docs/shared/collab.md` ("Embedding contract" and "Honest
limits") and each product's collaboration page.

```ts
editor.collaboration = {
	roomId: 'plan-2026',
	serverUrl: 'wss://sync.example.com',
	user: { name: 'Ada', color: '#2b6cb0', role: 'collaborator' },
};
```

In a framework, `ooxml-ui/bindings/collaboration` gives your own Share button and people list the same
state with `join` and `leave`; the `collaboration` property always wins over `join` (see the binding
kit's README, `src/ui/src/bindings/README.md`).

## Letting your assistant drive the open editor

A host's own assistant (a chat panel, an agent behind your backend) can read and edit a document
that is open on screen with the same tools the MCP servers and the suite's assistant use. Register
each mounted editor with a `LiveToolHost` from `ooxml-core/automation`, then call tools by name:

```ts
import { automationTools, createLiveToolHost, liveEditorFromElement } from 'ooxml-core/automation';
import { pptxTools } from 'ooxml-core/pptx/automation';

const host = createLiveToolHost([...Object.values(automationTools).flat(), ...pptxTools], {
	// Optional: show a diff from `before` and `after` and return false to discard the edit.
	review: async ({ tool, before, after }) => confirmWithUser(tool, before, after),
});
const forget = host.register('budget', liveEditorFromElement('xlsx', sheetElement, 'Budget.xlsx'));

host.describe(); // function-calling specs for the open formats, each requiring a `target`
await host.call('xlsx_set_cells', {
	target: 'budget',
	params: { sheetIndex: 0, cells: [{ address: 'B2', input: '=SUM(B3:B9)' }] },
});
```

A PowerPoint viewer has no editor element yet, so register it with its handle and however your app
loads a deck: `host.register('deck', { format: 'pptx', save: () => viewer.getContent(), load: showDeck })`.

- **Every call names its document.** `target` is required and there is no "current document", so one
  assistant can work across several open editors without editing the wrong one. `host.targets()`
  lists what is registered, with each document's format and read-only state, for the model's prompt.
- **Reads see unsaved work.** A read runs on what the editor would save now, so it includes edits the
  user has not saved.
- **Edits respect the editor.** A read-only editor is never edited. An edit is refused (nothing is
  loaded) when the user changed the document while the tool or your `review` ran (the revision and
  modified date PowerPoint saves restamp do not count as a change), and edits to one
  document run one at a time. `review` is where a host asks the user to accept a change.
- **Edits can be turned off.** While the `allowEdits` option returns `false`, edit tools are neither
  described nor run. `aiWriteMode(policy, wanted)` from `ooxml-core/ai` holds a wanted `review`,
  `auto` or `read-only` to a deployment's policy.
- **A shared document is refused** where loading a file would replace the room's document for
  everyone (Word and Excel); Visio merges the change.
- **Create tools are not offered**: they have no document to target. Build the file with the tool
  and open it as a new document yourself.
- **Not a transaction.** The tools work on bytes. An accepted edit reaches a Word, Excel or Visio
  editor that has `replaceContent` as an in-place change: the document is marked as changed and the
  change events fire, but no load event does. Word and Excel keep the selection and start the undo
  history over; Visio keeps the page and zoom and makes the edit one undo step. An editor that a host
  registers without `replaceContent` gets the edit as a document load, so its selection and undo
  history are not carried over.
- Like capabilities, this is a client-side convenience, not access control: enforce what an agent
  may change on your server.

In a framework, `ooxml-ui/bindings/assistant` wraps this for mounted editors: hooks register the editor
and clean up, and every edit waits in reactive `pending` state for `approve` or `reject`.

A Teams client has its own host, `createLiveTeamsHost({ review })`: it lists conversations, reads
recent messages and drafts a message, which is posted only when `review` resolves to `true`. There is
no automatic mode, because a message goes to other people in the user's name.

For a headless backend with no editor on screen, use the tools on bytes directly (`docs/shared/mcp.md`).

## Marking spelling and grammar as people type

No product ships a dictionary or a grammar checker. `customization.proofing` connects services you
run or choose, and by default they get text only when the user starts a command. Set `asYouType` to
have the text marked while it is written, as Office does:

```ts
import type { ProofingProviders } from 'ooxml-core/embedding';

const proofing: ProofingProviders = {
	language: 'en-US', // for text that names no language of its own
	asYouType: true,
	spelling: {
		// Only the words the service does not know, each with its suggestions.
		check: (words, { language, signal } = {}) => askSpelling(words, language, signal),
		addWord: (word, language) => addToDictionary(word, language),
	},
	grammar: {
		// One list of findings for each passage: { start, end, kind, message?, rule?, suggestions? }.
		check: (passages, { signal } = {}) => askGrammar(passages, signal),
	},
};
```

Either service is enough. `spelling` gets words, each once for each language; `grammar` gets whole
paragraphs, or the part of one in one language, and may report spelling too. `start` and `end` count
UTF-16 units of the passage's `text`, where U+FFFC stands for whatever is not checked. A finding that
is out of range or cuts a character in two is dropped; one around U+FFFC is marked but offers no
suggestion, because that would take away what stands there. A suggestion is one line of plain text.

- **It is off unless you set it.** A host that already passes a provider gave it for commands. Text
  that leaves while somebody types is a different promise, so it needs your choice, and the user can
  still turn it off (Options > Proofing > Check spelling as you type).
- Requests are small, one at a time for each service, start after a pause in typing and stop when the
  document closes. Honour `signal`. A rejected or late answer (30 seconds) is a failure: the service
  is asked again after 5 seconds, then less and less often.
- In a shared document the text includes what other people wrote, and each person's editor asks for
  itself.
- With `grammar` alone, the browser's own checker goes on marking spelling.
- Read-only, final and protected documents are not checked. See [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md#proofing-providers-and-excels-host-links).

| Product    | Marks the text while it is typed                                                          |
| ---------- | ----------------------------------------------------------------------------------------- |
| Word       | Yes: the main text, and headers, footers and notes while they are open                    |
| PowerPoint | Yes: the shape or text box being edited. Table cells and notes keep the browser's checker |
| Excel      | No, as in Excel. Review > Spelling asks the service                                       |
| Visio      | Not yet: its text box is marked by the browser's own checker                              |

In PowerPoint, `asYouType` also turns on File > Options > Proofing > Check spelling as you type,
which is off otherwise. Set `options.defaults['proofing.checkSpellingAsYouType']` to `false` to
leave it off until the user wants it. The marks are drawn with the browser's custom highlights
(Chrome and Edge 105, Safari 17.2, Firefox 146); an older browser keeps its own checker and sends
nothing.

The [Word demo](https://christophervr.github.io/ooxml/docx/demo/?sample=1&proofing=1) and the
[PowerPoint demo](https://christophervr.github.io/ooxml/pptx/demo/?proofing=1) open with a sample
service that runs in the page.

## Framework handles

Every framework adapter exposes the same imperative handle as its product's contract, built by the
binding kit (`ooxml-ui/bindings`, see `src/ui/src/bindings/README.md`): a React `ref`, a Vue template
ref, a Solid `editorRef` callback, an Angular component instance or a Svelte component instance. The
members are listed per product in its contract (Word: `EDITOR_CONTRACT.handle` in
`viewers/docx/packages/bindings/src/contract.ts`). Before the editor is mounted, a property read or
a method call throws the product's "not mounted" error, an async method rejects, `markClean()` does
nothing and `dirty` reads `false`. Call handle methods from event handlers or after the first mount.

## Building blocks vs the full editor

The full editors (`<docx-editor>`, `<xlsx-editor>`, `<visio-viewer>`, the PowerPoint viewer) bring the
chrome, and `customization` trims it. To compose your own layout, each product also exports its
toolbar, canvas and panes separately (React: `useViewerBuildingBlocks` plus the element components).
Building blocks are read-only until the host passes `canEdit: true`, and take no `readOnly`,
`customization` or `storage`: you own the chrome, so you own those decisions. React's PowerPoint
building blocks also return `actions` (host-owned image, media, hyperlink, SmartArt, chart, equation,
Find / Replace and layout operations, the password protection, document properties, font
embedding and digital signature state and operations, Set Up Slide Show, Custom Shows and the
shortcut catalogue (Broadcast is reported unsupported: it needs a collaboration service), and which
toolbar actions need UI you render; see
`docs/pptx/react/hooks.md`). See
`docs/<product>/building-blocks.md` (Word, Excel and Visio; PowerPoint's chrome is described in `docs/pptx/guide/customization.md`).

## Known limits

- No region replacement outside PowerPoint: Word, Excel and Visio cannot swap their panes, dialogs or
  built-in File tab pages (host File tab pages, ribbon tabs and menu commands work).
- PowerPoint raises `file-command` only for [embedded Office files](#office-files-inside-a-document);
  use `storage` and `onOpenFile` for the rest.
- Word and Excel offer AutoRecover for named files opened through the editor's file loader. Excel
  skips recovery for password-protected workbooks.
- Exports (CSV, text, image) and Print still use the browser; `storage` covers Save, Save As and Open.
- React's headless `useViewerBuildingBlocks` takes no `storage` (nor `customization`); use the full
  component for those.
- Teams has no chrome or feature switches.
- Vanilla PowerPoint takes `customization` as an initial option only; change it at runtime with
  `setCustomization`.
- Capabilities, roles and `readOnly` are UI policy on the client, not protection of the bytes.
- Host labels (menu commands, File tab pages, ribbon tabs) are not translated; localise them yourself.
