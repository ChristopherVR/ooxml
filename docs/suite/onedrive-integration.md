# OneDrive storage and sharing integration

Word, Excel, PowerPoint and Visio use one optional OneDrive connection from
`ooxml-core/embedding/onedrive`. It resolves an authorized sharing link, downloads the file,
and saves edited native Office bytes to the same drive item. OpenTeams can share a link to that
item; it is not another Office document editor.

By default this is explicit file storage and sharing. On Save it can combine independent edits to a
package when a format's merger is configured
(see [Automatically combine concurrent edits during Save](#automatically-combine-concurrent-edits-during-save)).
A host can also turn on [live changes](#live-changes): an open document then shows what others
store, and saves its own edits by itself. Neither uses Microsoft Office's own coauthoring protocol or
connects it to the viewers' collaboration rooms.

New to this? The [OneDrive quick start](onedrive-quickstart.md) walks through app registration,
sign-in, choosing a file and a complete React PowerPoint example, with screenshots.

## Package reference

Install `ooxml-core` as a direct dependency of a host that imports the adapter. Do not rely on
an editor's transitive dependencies being accessible to your application.

| Package type                 | Package or entry                                                                                                                           | Integration point                                                                                                                                        |
| ---------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------ | -------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Shared headless connection   | `ooxml-core/embedding/onedrive`                                                                                                            | `createOneDriveClient`, `createOneDriveSession`, typed file identities and conflict errors.                                                              |
| Shared storage contract      | `ooxml-core/embedding`                                                                                                                     | `DocumentStorage`; the same storage object is accepted by the product editors.                                                                           |
| Headless format engines      | `ooxml-core/docx`, `ooxml-core/xlsx`, `ooxml-core/pptx`, `ooxml-core/visio`                                                                | Read/write bytes with the format's existing model API, then call the shared session.                                                                     |
| Compatibility model packages | `docx-core`, `@christophervr/xlsx-core`, `pptx-viewer-core`, `visio-core`                                                                  | Model facades; import the OneDrive connection from `ooxml-core`, not these facades.                                                                      |
| Product elements             | `ooxml-ui/docx`, `ooxml-ui/xlsx`, `ooxml-ui/pptx`, `ooxml-ui/visio`                                                                        | Existing load/export methods and `storage` property/option.                                                                                              |
| Word bindings                | `docx-{react,vue,angular,svelte,solid,vanilla}-viewer`                                                                                     | One `<docx-editor>` storage contract, forwarded by every binding.                                                                                        |
| Excel bindings               | `@christophervr/xlsx-react-viewer`; `xlsx-{vue,angular,svelte,solid,vanilla}-viewer`                                                       | One `<xlsx-editor>` storage contract, forwarded by every binding.                                                                                        |
| PowerPoint bindings          | `pptx-{react,vue,angular,svelte,vanilla}-viewer`                                                                                           | Shared `storage` prop/input/option; each binding has its existing byte API.                                                                              |
| Visio bindings               | `visio-{react,vue,angular,svelte,solid,vanilla}-viewer`                                                                                    | One `<visio-viewer>` storage contract, forwarded by every binding.                                                                                       |
| OpenTeams bindings           | `openteams-{react,vue,angular,svelte,solid,vanilla}-viewer`                                                                                | Share the authorized OneDrive URL through the host's existing chat/file actions.                                                                         |
| CLI/MCP/server packages      | `@christophervr/pptx-viewer`, `ooxml-mcp`, `pptx-viewer-mcp`, `docx-viewer-mcp`, `xlsx-viewer-mcp`, `visio-viewer-mcp`, `openteams-server` | Do not acquire Microsoft credentials or enable OneDrive automatically. An authorized host may use the headless adapter and pass bytes to existing tools. |
| Integrated Office app        | Private `ooxml-office` (`viewers/office-suite`)                                                                                            | Configure the host token provider before bootstrap; all four document editors use one connection flow.                                                   |

The earlier `ooxml-ui/pptx/onedrive` path is a compatibility surface. New hosts should use the
format-neutral core subpath. There is no shipped simulated service or simulated OneDrive demo.

## Authentication and item permissions

The application embedding the editors owns Microsoft sign-in. Register an application in
Microsoft Entra, configure its supported account types and redirect URIs, and use an appropriate
Microsoft authentication library or an existing authorized host session. A browser application
uses the authorization code flow with PKCE and must not embed a client secret.

```ts
import { createOneDriveClient, createOneDriveSession } from 'ooxml-core/embedding/onedrive';

const drive = createOneDriveClient({
	getAccessToken: () => microsoftSession.getGraphAccessToken(),
	canWrite: (file) => permissionService.canUpdate(file.driveId, file.itemId),
});

const opened = await drive.open(oneDriveSharingLink);
const session = createOneDriveSession(drive, opened);
const canEdit = opened.file.access === 'write';
// Give opened.bytes and canEdit to the editor, and session.storage to native Save.
```

`microsoftSession`, `permissionService` and `oneDriveSharingLink` are host-owned integration
points in this example, not bundled services. The adapter requests a fresh token when a Graph
operation needs it; the host handles expiry and interactive sign-in. No Microsoft application ID,
sign-in popup, account cache or credential persistence is supplied by the adapter.

Microsoft currently documents delegated `Files.ReadWrite` as the least privileged scope for
sharing-link resolution, upload sessions and link creation. Request only the scopes your actual
endpoints require, and respect tenant consent and Conditional Access. See
[shared-item access](https://learn.microsoft.com/en-us/graph/api/shares-get?view=graph-rest-1.0),
[upload sessions](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0)
and [link creation](https://learn.microsoft.com/en-us/graph/api/driveitem-createlink?view=graph-rest-1.0).

An access token's scopes do not prove that the user can edit a particular file. A trusted host
permission resolver supplies `canWrite`; unknown access remains read-only. Set the editor's
host read-only restriction before loading or exposing the file. Microsoft still authorizes
every service request, including permissions that change during an editing session.

Local Office profiles and OpenTeams display identities do not constitute Microsoft authentication.
Tokens, input sharing links, temporary download URLs and upload-session URLs must not be placed
in document metadata, analytics, logs, query strings or durable application preferences.

### Personal Microsoft accounts

Personal OneDrive is an intended account type. Configure the host registration to allow personal
Microsoft accounts, or both organizational and personal accounts. Use the Microsoft identity
platform's `consumers` authority for personal-only sign-in, or `common` when the registration
accepts both. The host requests a Microsoft Graph delegated token with `Files.ReadWrite` for
this storage flow. Microsoft's [delegated authorization guide](https://learn.microsoft.com/en-us/graph/auth-v2-user)
describes these authority, client and redirect parameters; the
[permission reference](https://learn.microsoft.com/en-us/graph/permissions-reference#filesreadwrite)
lists personal-account availability.

A login URL from a Microsoft account settings page belongs to that Microsoft application. Its
`client_id`, redirect target and requested resource scope do not authorize this application to
read or write Graph files. Do not reuse another application's client ID or redirect URI. Have
the host authentication library generate a request using its own registered values and PKCE:

```text
https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize
  ?client_id=YOUR_REGISTERED_APPLICATION_ID
  &response_type=code
  &redirect_uri=YOUR_REGISTERED_AND_URL_ENCODED_REDIRECT_URI
  &scope=Files.ReadWrite%20openid%20profile
  &code_challenge=YOUR_GENERATED_PKCE_CHALLENGE
  &code_challenge_method=S256
  &state=YOUR_GENERATED_CSRF_STATE
```

Line breaks are for explanation; this is an anatomy reference, not a URL to paste and run.
The library also retains and checks the generated state and PKCE verifier. An existing personal
Microsoft account does not eliminate the need for an authorized application. For a first API
check without creating a registration, follow the [Graph Explorer test path](#testing).

For a personal-account test restricted to the user's own drive, the host can deliberately allow
edits only when the returned item belongs to that verified owned drive:

```ts
const getAccessToken = () => microsoftSession.getGraphAccessToken();
const response = await fetch('https://graph.microsoft.com/v1.0/me/drive?$select=id', {
	headers: { Authorization: `Bearer ${await getAccessToken()}` },
	credentials: 'omit',
	redirect: 'error',
});
if (!response.ok) throw new Error('Could not identify the signed-in user drive.');
const ownedDrive = await response.json();
if (typeof ownedDrive.id !== 'string') throw new Error('Missing owned drive identity.');

const drive = createOneDriveClient({
	getAccessToken,
	canWrite: (file) => file.driveId === ownedDrive.id,
});
```

This is an explicit host policy for testing files on the verified personal drive, not discovery
of effective access for arbitrary shared files. External/shared drive items remain read-only
under this policy. Microsoft still enforces permission changes, locks and restrictions on every
write. A broader host needs an appropriate item-specific permission policy; do not infer one
from an "edit" link or the presence of a write scope alone.

## Open, save and close

The supported native types are `.docx`, `.xlsx`, `.pptx` and `.vsdx`. The client selects the
type from the returned file metadata; it does not parse or convert Office content. Route the
returned bytes to the matching editor and reject a mismatched type before replacing an open file.

| Method                                           | Purpose                                                                                  |
| ------------------------------------------------ | ---------------------------------------------------------------------------------------- |
| `drive.open(sharingLink, { signal })`            | Resolve an HTTPS OneDrive/SharePoint sharing link and download its file.                 |
| `drive.read(file, { signal })`                   | Read the latest file by drive/item identity without retaining its original sharing link. |
| `drive.save(file, bytes, { signal })`            | Conditional update of an existing item; callers retain the returned revision.            |
| `drive.saveCopy(file, bytes, name, { signal })`  | Create a separate sibling file rather than replacing the original.                       |
| `drive.share(file, { type, scope }, { signal })` | Create an explicitly selected view/edit sharing link (Graph may return an existing one). |
| `session.save(bytes)`                            | Serialize saves and retain the loaded baseline for meaningful conflict handling.         |
| `session.reload()`                               | Explicitly adopt the latest cloud revision; reload the returned bytes into the editor.   |
| `session.saveCopy(bytes, name)`                  | Save a separate cloud copy and continue the session against that copy.                   |
| `session.getSnapshot()`                          | Read the current file identity, baseline and any retained conflict.                      |
| `session.storage`                                | `DocumentStorage` adapter for native Save and supported native Save As.                  |

Defaults are a 32 MiB byte bound and a 60 second operation timeout. `maxBytes`, `timeoutMs`
and `fetch` can be supplied to the client. An `AbortSignal` cancels client operations. Cancel
or disregard obsolete results when switching documents, signing out or disposing a host.

Download uses Graph's preauthenticated download URL without forwarding the Graph bearer token.
See [Microsoft's browser download guidance](https://learn.microsoft.com/en-us/graph/api/driveitem-get-content?view=graph-rest-1.0).
Persist safe drive/item/revision metadata and any required local baseline bytes, rather than a
temporary transfer URL. Baselines are document content and must follow the host's storage policy.

Native Save only succeeds after the storage promise resolves. Mark the editor clean and show
"Saved to OneDrive" only after that success. Serializing bytes, saving a local checkpoint or
starting an upload is not evidence of a successful cloud save. Keep edits made during an upload
dirty until those newer edits are saved too. Serialize cloud operations per document.

PowerPoint's native save methods report failures through the binding's error callback and notice
stack; some methods resolve rather than reject. Observe that callback as well as storage failures.
Word, Excel and Visio raise a cancelable `file-command` before their normal storage behavior. A
host that prevents it must perform the save itself; it must not also expect `storage.save` to run.

## Word (DOCX)

The plain element accepts `storage`, `readOnly`, `fileName` and `load(bytes)`. Its `saveBytes()`
exports DOCX without invoking storage. Every framework handle has `load(bytes)`, `save()` returning
a `Blob`, `markClean()` and `dirty`; use `new Uint8Array(await blob.arrayBuffer())` when exporting
through a handle. `save()` does not mark the document clean.

```ts
editor.storage = session.storage;
editor.readOnly = !canEdit;
editor.fileName = opened.file.name;
await editor.load(opened.bytes);
// A custom host Save button:
await session.save(await editor.saveBytes());
// Call markClean() only if no edit occurred after the exported snapshot.
```

To browse OneDrive from File > Open instead, pass the provider as `fileProviders` (a property of
the element and a prop of every binding): File > Open then lists "This device" and the provider, and
a chosen file loads, saves through its own storage and is read-only when `canEdit` is false.

Do not feed a OneDrive sharing-page URL to a generic `src` loader. Resolve the link first.
The Word connection is documented beside the [Word viewer](../docx/onedrive.md).

## Excel (XLSX)

The element and framework handles expose `load(bytes, fileName?)`, `saveBytes('xlsx')` and
`markClean()`. Pass the same `storage` object and a host `readOnly` restriction in every binding.
Flush an active cell edit through the editor's normal save path before exporting. CSV is a
separate export, not bytes that may replace an XLSX item.

```ts
editor.storage = session.storage;
editor.readOnly = !canEdit;
await editor.load(opened.bytes, opened.file.name);
await session.save(await editor.saveBytes('xlsx'));
// Call markClean() only if no edit occurred after the exported snapshot.
```

See the [Excel integration reference](../xlsx/onedrive.md). External workbook links,
Power Query, macro behavior and formula/rendering limitations are unchanged by cloud storage.

## PowerPoint (PPTX)

| Binding | Load                                  | Restrict editing              | Export without downloading        |
| ------- | ------------------------------------- | ----------------------------- | --------------------------------- |
| React   | `content={opened.bytes}`              | `canEdit={canEdit}`           | `await ref.current.getContent()`  |
| Vue     | `:content="opened.bytes"`             | `:can-edit="canEdit"`         | `await viewer.value.getContent()` |
| Angular | `[content]="opened.bytes"`            | `[canEdit]="canEdit"`         | `await viewer.getContent()`       |
| Svelte  | `source={opened.bytes}`               | `canEdit={canEdit}`           | `await viewer.getContent()`       |
| Vanilla | `await viewer.loadFile(opened.bytes)` | `viewer.setEditable(canEdit)` | `await viewer.save()`             |

Pass `storage: session.storage` through the binding's existing prop/input/option. `onOpenFile`
can open the host's OneDrive link chooser. Native Save now goes through the same storage object
as a custom host Save button. Avoid reassigning the source after each save, which would reset
the editing session. PPT/PPTM/PPSX exports must remain separate files and must not replace the
connected PPTX. See [PowerPoint integration](../pptx/guide/onedrive.md).

## Visio (VSDX)

The element and framework handles expose `load(...)` and `exportVsdx()`, whose result includes
`bytes` and the writer's diagnostics. Native File Save delegates to `storage`. Forward `canEdit`,
`readOnly` and `storage` through the binding's options/props, then load the returned bytes using the existing
Visio load contract. For a custom Save button, call `await session.save((await viewer.exportVsdx()).bytes)`.
Review export diagnostics before claiming that unsupported diagram content was preserved.
Legacy `.vsd` previews are not supported native cloud editing targets.

See [Visio integration](../visio/onedrive.md).

## Automatically combine concurrent edits during Save

Prefer `createOneDriveSession` over a bare `drive.save` callback. The suite registers a
format-aware merger for every Office product. When a revision conflicts, it reads the latest
OneDrive file and combines changes from the opened baseline, local edits and remote version.
Independent changes are saved together against the latest revision, and the combined document
is loaded back into the editor. Copy/version recovery is used only when changes cannot be combined.

Embedded package consumers opt into the same behavior through the session's `merge` callback:

```ts
import { mergeDocxSnapshots } from 'ooxml-core/docx';

const session = createOneDriveSession(drive, opened, {
	merge: ({ base, local, remote, choices }) =>
		mergeDocxSnapshots(base.bytes, local, remote.bytes, { choices }),
	maxMergeAttempts: 3,
});
```

A file opened through File > Open needs none of this. Each editor hands its own format's merger to
the storage with every save (`DocumentSaveMeta.merge`), and it is used when the host set no merger.
The storage client itself imports no Office engine. A host's own merger, or `merge: false`, wins:

```ts
import type { OneDriveMerger } from 'ooxml-core/embedding/onedrive';
import { mergeDocxSnapshots } from 'ooxml-core/docx';
import { mergePptxSnapshots } from 'ooxml-core/pptx';

// A provider merger receives { base, local, remote, kind, choices, signal }; wrap the format function.
const wordMerge: OneDriveMerger = ({ base, local, remote, choices }) =>
	mergeDocxSnapshots(base.bytes, local, remote.bytes, { choices });
const slidesMerge: OneDriveMerger = ({ base, local, remote, choices }) =>
	mergePptxSnapshots(base.bytes, local, remote.bytes, { choices });

createOneDriveFileProvider({
	getAccessToken,
	signIn,
	mergers: { docx: wordMerge, pptx: slidesMerge }, // optional, per format: in place of the editor's
	// merge: myMerge, // your own merge for every format, in place of `mergers`
	// merge: false, // never merge: a newer OneDrive version always opens the conflict choices
	maxMergeAttempts: 3, // default 3 when a merge applies, otherwise 1
});
```

The Office app reads `merge` (`false` or your own function), `mergers` (replace a format's merger,
or disable it with `{ xlsx: undefined }`) and `maxMergeAttempts` from `ooxmlOneDriveOptions` the
same way.

| Product    | Merger                   | Import                    |
| ---------- | ------------------------ | ------------------------- |
| Word       | `mergeDocxSnapshots`     | `ooxml-core/docx`         |
| Excel      | `mergeWorkbookSnapshots` | `ooxml-core/xlsx/collab`  |
| PowerPoint | `mergePptxSnapshots`     | `ooxml-core/pptx`         |
| Visio      | `mergeDrawingSnapshots`  | `ooxml-core/visio/collab` |

Each format function takes `(baseBytes, localBytes, remoteBytes, { choices })` and returns either
`{ status: 'merged', bytes }` or `{ status: 'unresolved', issues, overlaps }`; `choices` and
`overlaps` are optional, see [below](#choose-a-version-for-each-overlap). A `mergers` or `merge` entry
(an `OneDriveMerger`, also the session's `merge`) receives
`{ base, local, remote, kind, choices, signal }` instead, so wrap the format function as shown above. The storage client keeps
Office engines out of its own bundle; hosts load the current format's merger as needed.
See [the suite's format router](../../viewers/office-suite/src/onedrive-merge.js).

After success, `session.getSnapshot().baseBytes` contains the actual saved document, including
remote edits. An embedding host must adopt those bytes, rather than leave its older local
snapshot visible. Reload only if the editor has no edits newer than the exported snapshot;
otherwise rebase those newer edits too. The suite locks the editor during Save and reloads the
combined result before enabling edits.

With `session.storage` (or a file provider) as the editor's `storage`, the editor does this itself. A
save that included edits of others resolves with `stored`: the bytes, the file name and `shown()`.
The editor shows that version, starts a new undo history (an undo must not take back what others
wrote), calls `shown()` and says under the ribbon that changes by others were combined. If you
edited on while it was saving, or the document cannot be replaced now, it keeps your document. The
session then still compares the next save with what the editor really shows, so that save combines
both again. A host that calls `session.save` itself must do the same with `getSnapshot().baseBytes`.

Word and PowerPoint combine independent source text/property edits and stable identified nodes;
same-position text insertions retain both strings in a deterministic order. One version may also
have edited, added, removed and moved paragraphs or runs without an ID while the other changed
different ones. The merge asks instead of guessing when both versions changed, moved or removed the
same item, when both added something at the same place, when one added something beside an item the
other moved or changed, when equal items (empty paragraphs, for example) can be matched in more than
one way, and when the result would hold a paragraph, a bookmark name or a comment's place twice. When
one version rewrote several items without an ID in a row, an addition between them or any change to
one of them asks too, since such edits can hide a shift; formatting many items does not. When both
removed an item without an ID and either has a paragraph (or, for a run, a run) with new text
anywhere in the part, it asks, since the item may have been edited and moved. An item without an ID
that one version edited and moved in place of another one counts as an edit of that one: text the
other version added beside its old place stays there. Tracked changes, bookmarks and other ranges
both versions numbered alike get ids of their own.

Office numbers relationships and names parts anew when it saves, so the merge pairs the parts of a
Word file or a presentation by what they are: slides, layouts and masters by their ids, headers and
footers by their content and the sections that use them, everything else by what leads to it. Notes,
comments, lists, slides, layouts and masters that both versions added are all kept, with ids of their
own. A footnote, comment, list or style that the merged text names stays, even if one version removed
it, and a note or comment goes with the last text that refers to it. The separators above the notes are
there once, also when both versions added the first note, and the settings name them. Every merge, also
one without a choice, checks that nothing in the result leads nowhere.

Each slide stays in one section of a presentation. If both versions moved slides between sections in a
way that does not fit together, such as two neighbouring slides across one boundary in opposite
directions, the merge asks whose sections to take. It names every section that the choice changes, and
shows the slides of each by the numbers they had in the opened file, so that a changed order is seen.
Everything outside these sections keeps the changes of both versions.

Excel compares the workbook entry by
entry: cells, notes, tables, rules, names and settings, and each drawing layer, PivotTable, slicer or
other group of parts with everything it relates to. Part names, relationship ids, and sheet, table and
format numbers may differ between the versions, as they do when Excel saved one of them. Inside a
drawing, charts, pictures and links are matched by what a relationship leads to and what uses it, so
a program that numbers them anew, or uses one relationship for equal ones, has not changed the drawing.

Visio drawings are compared cell by cell. A shape keeps its ID in both versions; shapes, pages,
masters, styles and layers that both added get numbers and names of their own, and one that both
added alike is kept once. The value and the formula of a cell go together. Window settings,
thumbnails, view positions and statistics are not edits: one version's are taken without asking. An
ID that one version freed and gave to another shape is recognised by its name, kind and place; a new
shape that has all of these in common with the deleted one counts as an edit of it. A page is
recognised by its name and shapes, a master by its base ID and a style by its name: if one version
replaced a page that the other drew on, the merge asks whether to keep the old page beside the new
one, and a page that was only renamed stays the same page. If two pages, masters or styles end up
with one name, the added one gets a number after its name (one of the two when both versions renamed
or added one), and the formulas and links that name it follow. After the merge, connectors are laid
out again when the two versions moved different shapes they are glued to; one that the editor cannot
lay out keeps the path of one version until a shape of it is moved.

These files are snapshots, so no merge reconstructs a missing real-time CRDT operation history.

Excel cells are matched by address. When one version inserted, deleted or sorted rows or columns, or
replaced most of a row, and the other changed something there (a value, format, note, row height or
column width, link, rule or drawing, or a formula elsewhere that refers there), the merge asks for a
version of those rows or columns, since the change would land beside another item. The choice includes
the tables, rules and drawings over them and every formula and name that refers to the sheet and that a
version changed. When rows and columns both moved, it is about the whole sheet. Edits above or left of an
insertion, rows appended at the end and separate cell edits still combine. A saved file does not
record a move, so the merge recognises it by content that is at another place now. It may therefore
also ask when someone typed values that look like a move, such as two swapped names. Sheets or tables
that both versions added under one name are both kept, the second under another name. After a merge
Excel calculates all formulas again when it opens the workbook.

The built-in mergers treat a custom ribbon, its local images and the workbook or
document's macro project as a unit. For example, a ribbon update can accompany
an independent cell edit. If one revision changes a button's callback and the
other changes VBA, or one removes a ribbon or a project, the merge asks
which version of the unit to take, with its signatures. The merge does not execute callbacks or fetch linked
images, and never makes a file runnable that was not.

Remote changes during a merge trigger a fresh rebase, bounded by `maxMergeAttempts` (default 3).
If the content cannot be combined, the session retains the baseline, local bytes and latest
remote bytes in a structured `OneDriveConflictError`, including optional diagnostic `issues`.
If no merger is supplied, only unchanged-content revision refresh is automatic.
If the remote bytes already equal the local save snapshot, the session acknowledges the existing
cloud result instead of creating a needless conflict, for example after a lost save response.
An HTTP 423 lock is reported as `OneDriveError` with code `locked`; it is not retried as a content conflict.

```ts
import { OneDriveConflictError } from 'ooxml-core/embedding/onedrive';

try {
	await session.save(await exportCurrentBytes());
} catch (error) {
	if (!(error instanceof OneDriveConflictError)) throw error;
	// All three are retained for a host preview or comparison:
	const { base, local, remote } = error.conflict;
	showConflictChoices({ base, local, remote });
}
```

`exportCurrentBytes` and `showConflictChoices` are host UI hooks. A useful recovery dialog offers:

1. **Save my edits as a OneDrive copy:** call `session.saveCopy(local, copyName)`, update the
   editor's file name and continue on the separate file. Do not overwrite the original.
2. **Keep local copy and open latest:** persist the local edited bytes as a recoverable file first,
   explicitly confirm replacing the open editor, then call `session.reload()` and load its result.
3. **Download my edits:** export the retained local bytes without changing the cloud item.
4. **Keep editing:** leave the original local editor open and retain the conflict.

The suite also offers **Download latest OneDrive version**, with a distinct filename, so the
user can inspect both files before choosing a recovery action. Downloading either version keeps
the recovery dialog open. Read-only cloud files show that state and disable the suite Save button.

### Choose a version for each overlap

When every overlap is one that the merger can name, the unresolved result lists them as `overlaps`,
and `error.conflict.overlaps` hands them to the host. Each has a stable `id`, its `part`, a `place`
to translate and `where` in English ("Paragraph 12", "Sheet1!B4", "Slide 3, Title 1"), and bounded
plain-text previews in `base`, `mine` and `theirs` (`null` where a version has nothing there). Save
again with a version for each one:

```ts
const choices = Object.fromEntries(
	error.conflict.overlaps.map((overlap) => [overlap.id, askUser(overlap)]), // 'mine' or 'theirs'
);
await session.save(local, { choices });
```

Every editor and the Office app offer this as **Choose for each change** (see
[the conflict dialog](#the-conflict-dialog)). Apply stays off until every overlap has
a version. The merge then runs again with the choices, under the same checks as an automatic one,
and is written against the latest revision. An `id` depends on what all three versions have at that
place. If OneDrive changes once more, the merge starts again from the opened file, choices for
overlaps that stayed the same still count, and the save asks about the others. Pass the earlier
choices along with the new ones when it asks again.

A chosen version is taken as a whole there: choosing yours for a paragraph drops the other version's
edits to that same paragraph. Everything else of both versions is kept.

| Product    | Can be chosen one by one                                                                                                                                                                                                                                                                                                                                                                                                                 |
| ---------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Word       | Paragraphs (also in tables, headers, footers, notes and comments) and runs of them that one version split, joined or moved; styles, lists, section, table, row and cell formatting; a table, header, footer, note or comment that one version removed; a chart with its workbook, a SmartArt, a picture or another object; the theme, settings and other parts; the macros and the ribbon                                                |
| Excel      | Cells, notes, comment threads, rows and columns (also moved ones, as a block); tables, array formulas, merged ranges, filters, rules, validation, names and links; drawings, PivotTables and slicers of a sheet; settings, styles, connections and other parts; a sheet, its name and the order of sheets                                                                                                                                |
| PowerPoint | Paragraphs and text bodies, a shape's position and size, fill, line and other formatting; table rows and cell formatting; a shape, chart, SmartArt, picture, media or table that both changed or one removed; a slide with its notes, its animations, transition and background; layouts, masters, themes, comments, sections, the presentation's settings; the macros and the ribbon                                                    |
| Visio      | Everything in a drawing: a shape's text with its formatting, position and size, fill, line, other formatting, picture, shape data, links, layers and protection; a connector's ends and path; the order of shapes and pages; page names, settings and backgrounds; masters, styles, comments, data recordsets, theme, properties and document settings; a shape, group, page or master that one version removed, with what depends on it |

A result has `overlaps` only if a choice for them leads to a valid file. Where the smallest units do
not fit together, Word and PowerPoint offer larger ones: a run of paragraphs, a whole table or shape,
a slide or header, and in the end the whole document. So choosing can lead to one more question, for
example about the slide when a removed shape has a new animation; pass the earlier choices along.
More than 500 overlaps are shown as groups of neighbours ("Paragraph 11 to 16"), each one choice.

In Excel, content that only makes sense together is one choice: a table with the cells of its names and
totals, an array formula with the range it fills, a filter with the rows it hides, a slicer with its
cache. The drawings of one sheet are chosen together. If a combination of choices would leave a formula
without its sheet or name, ranges over each other or a slicer without its table, the merge offers larger
units instead: whole sheets, one choice for the settings of the workbook, and at last the whole document.
More than 500 overlaps are offered as ranges, then as sheets.

Macros, their signatures and a custom ribbon are one choice in Excel, also when only one version removed
them. They come from one version as they are, with the sheets that were added or removed together with
their modules. A merge never trusts a project that its version did not trust.

In Visio, what cannot be separated is one choice: a removed group with its
members and connectors, for example, or two groups that share a shape. With more than 500 overlaps
it offers whole shapes, then whole pages, masters and the document's settings.

Only the whole-file choices above remain for a signed package, a file whose format changed, a file that
cannot be read, and an edited macro project that still carries the signature of other code.

Do not clear dirty state on a failed save, remove `If-Match`, or retry an unmerged local snapshot
against a newer revision. Unsupported or overlapping edits require explicit recovery; the format
mergers do not claim that arbitrary independently changed Office files always merge safely.

### The conflict dialog

When a save meets changes it cannot combine, Word, Excel, PowerPoint (all five bindings), Visio and the
Office app show the same dialog, `<office-ui-save-conflict>` from `ooxml-ui`, in the editor's display
language (English, French, Spanish, German, Chinese, Japanese or Korean). It offers, in this order:

1. **Choose for each change**, when the merger could name every overlap: a list of the conflicts, each
   with the place, the text before, **My changes** and **Changes by others**. **Use my changes for the
   remaining conflicts** (or the other side) fills in the rest, and **Next conflict to resolve** goes
   to the next open one.
2. **Save a copy**: your version becomes a new file and the document goes on as that copy.
3. **Discard my changes and open the latest version**: your version is downloaded first (the Office app
   keeps it in its library instead).
4. Downloads of your version, the latest version, or all versions in one `.zip`.
5. **Keep editing**, also with Escape: nothing is saved and the document stays marked as changed.

Nothing is written to the storage before **Apply and save**. If the file changes again meanwhile, the
dialog opens again with the choices that still apply. No option is needed: it works for any
`DocumentStorage` whose `save` rejects with a `StorageConflictError` (or an error with the same
`conflict`). A storage that rejects with anything else behaves as before. A host with its own session can show the dialog with
`askOfficeSaveConflict` from `ooxml-ui`.

### Compared with Microsoft Office

What Microsoft documents publicly, read in December 2026:

| Application | What Office does                                                                                                                                                                                                                                                                                   | Source                                                                                                                                                                                                                                                                              |
| ----------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Word        | An error bar offers **Save a Copy** and **Discard Changes**, or **Resolve**: the conflicts are then shown like tracked changes, to accept or reject one after the other with **Next** on the **Conflicts** tab. Word may also keep them in the document as tracked changes ("Recovered Conflicts") | [Troubleshoot common coauthoring errors](https://support.microsoft.com/en-us/word/troubleshoot-common-coauthoring-errors)                                                                                                                                                           |
| PowerPoint  | Changes that do not conflict are merged on save. **Resolve Conflict** shows both versions of each slide, with **My Changes** or **Changes by Others**, **Next**, **Previous**, **Do this for remaining conflicts** and **Done**                                                                    | [Work together on PowerPoint presentations](https://support.microsoft.com/en-US/PowerPoint/work-together-on-powerpoint-presentations)                                                                                                                                               |
| Excel       | No support page was found. Users quote **Save a Copy** and **Discard My Changes**. The older shared workbook asks per cell, or lets one side win                                                                                                                                                   | [Question 5159248](https://learn.microsoft.com/en-us/answers/questions/5159248), [question 4982120](https://learn.microsoft.com/en-us/answers/questions/4982120), [Workbook.ConflictResolution](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.conflictresolution) |

The title (**Resolve conflicts**), the names of the two sides, the choice for the remaining conflicts,
and the order (resolve, then a copy, then discard) follow these pages. This is based on the
documentation, not on a comparison with the running applications, and only the English wording was
compared. It differs on purpose:

- **One list for all four products** instead of a screen per conflict or tracked changes. The versions
  are shown as text, with a list of formatting differences, not as pictures of the slide.
- **Nothing is written until every conflict has a choice.** Word can save with conflicts left in the
  document as tracked changes; that is not offered here.
- **Discarding keeps your version** as a download or a library file.
- **Whole versions can be downloaded**, also when a choice for each change is not possible.

The revision condition is checked when Graph creates the upload session. It is not an exclusive
lock through final commit, and a lost response can leave the outcome uncertain. Check the latest
file before deliberately retrying an interrupted upload. The current adapter does not resume
abandoned upload sessions. These limits follow the implemented request flow, not a guarantee of
Microsoft Office coauthoring. See the [upload-session reference](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0).

## Live changes

With `live`, an open document follows its OneDrive file. When somebody saves the file, in Microsoft
Office or here, the editor combines that version with the unsaved edits and applies the difference as
edits, so the caret, the selection and undo stay. Your own edits are saved a moment after you
stop typing.

```ts
const session = createOneDriveSession(client, opened, { merge, live: true });
// The same option on createOneDriveFileProvider, and in ooxmlOneDriveOptions for the Office app.
editor.storage = session.storage;
```

It is **off by default**, because it sends requests by itself and saves without being asked. An
**AutoSave** switch in the editor turns it off for the open document. `live` also takes an object:

| Option          | Default | Behavior                                                                                                     |
| --------------- | ------- | ------------------------------------------------------------------------------------------------------------ |
| `notifications` | `true`  | Connect to the notification service Graph names for the drive. `false` only asks Graph for the file revision |
| `pollMs`        | `15000` | Time between two questions while there are no notifications; at least `5000`                                 |
| `WebSocket`     | global  | The WebSocket to use where the platform has none, or a wrapped one                                           |

How a change is noticed: Graph's
[`subscriptions/socketIo`](https://learn.microsoft.com/en-us/graph/api/subscriptions-socketio)
returns an address that reports that something in the drive changed, not what. The editor then asks
for the file's revision and downloads the file only when its content changed. Without that address
(or when the connection is refused) it asks at the interval above, less often in a hidden tab, and it
waits as long as Graph's `Retry-After` says. It asks at most every two seconds, however often a busy
drive reports changes; nothing that happened meanwhile is missed. `Retry-After` also holds back
saves that run by themselves. Your own **Save** is always tried at once.

What happens in the special cases:

| Case                                                | Result                                                                                                                                  |
| --------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------- |
| Both changed the same place                         | Nothing is overwritten and saving by itself pauses. **Save** opens the [dialog to choose a version](#choose-a-version-for-each-overlap) |
| The file is locked, for example by Microsoft Office | Changes by others still arrive. Your edits stay in the editor and are saved when the lock is gone                                       |
| OneDrive cannot be reached                          | You go on editing; the editor tries again, less and less often                                                                          |
| The file became another format                      | It is not applied. **Save** explains it                                                                                                 |
| A save got no answer                                | It may be stored all the same. A version that turns out to be that save is never taken for the edit of somebody else                    |
| Two tabs of the Office app have the file open       | They share one library entry. A tab waits while the other has edits it could not send yet, then goes on from what that one stored       |
| The file is one of this device (picked or dropped)  | It is not followed and not saved by itself until you save it to the storage yourself                                                    |
| A file could not be opened                          | The document that stays open is never saved to the storage that was set for the other one                                               |
| You set the `storage` of the next file first        | The open document is not followed and not saved by itself until the next file is open, or you save it there or set its storage again    |
| A recovery copy was restored                        | It is not followed and not saved by itself. In Word and Excel, **Save** combines it with what others stored since, or asks              |

Your own `VersionedStorageProvider` has live changes when it implements `watch` beside `latest` and
`sameContent`, and the session is created with `live: true`. Two fields of an error tell the editor
how to wait: `code: 'locked'` says that the file is in use and is shown, `code: 'busy'` says "not now"
and is waited out quietly. `retryAfterMs` is the least time until the next try. When you create a
session for a document whose last save was never answered, pass those bytes as `unanswered`.

Limits:

- **Changes come per stored version, not per keystroke.** People in Microsoft Office are seen when
  their app stores the file (with its AutoSave on, this happens by itself). Their cursors and names
  are not shown.
- **Microsoft Office can keep the file locked while it is open there.** Then your edits reach the others
  only after the lock is gone. Graph has no documented way to ask how long that is.
- **It was tested against a simulated Graph service and a real socket.io server, not against live
  OneDrive** or together with a running Microsoft Office.
- For simultaneous typing with cursors, use the editors' own collaboration (`ooxml-core/collab`);
  everybody then works in these editors.

## Browse files

`createOneDriveFileProvider` (`ooxml-core/embedding/onedrive`) implements `CloudFileProvider`, so File > Open can browse the signed-in user's files instead of asking for a sharing link. The host still owns sign-in and tokens:

```ts
const provider = createOneDriveFileProvider({
	getAccessToken, // as for the client; called once per operation
	canWrite, // the host's write policy, unchanged
	signIn: async () => ({ name, email }), // show your sign-in UI; resolve when getAccessToken works
	signOut, // optional
	account, // optional: already signed in
	mergers: { docx: wordMerge }, // optional, by kind: your own OneDriveMerger in place of the editor's
});
```

- `list(folderId?)`, `recent()` and `search(query)` return `CloudListing` pages; `next` is a Graph `@odata.nextLink` that the client accepts only if it is an `https://graph.microsoft.com/` URL (the bearer token goes nowhere else). Requests use `$select` and `$top` (default 100, maximum 200).
- Entry ids are `${driveId}!${itemId}` with any `!` inside a part percent-encoded, so SharePoint drive ids and personal item ids round-trip. Recent items that arrive as `remoteItem` resolve to the target's drive and item id. OneNote packages and non-Office files are listed without a `kind`.
- `open(entry)` makes one metadata request and one download (no sharing link); `openLink(link)` keeps the sharing-link flow. Both return a `storage` backed by a `createOneDriveSession`, so Save, Save As and conflict merging behave as before. `canEdit` is true only when `canWrite` approved the file. Without `mergers` the editor's own merger is used; core never imports a format to supply one.
- While signed out, every call rejects with `OneDriveError('authentication')`. `subscribe` notifies on sign-in and sign-out.
- Tokens, download URLs and sharing links are never logged or stored by the provider.

### Performance notes

- The write policy (`canWrite`) runs while the bytes download, not before. `client.metadata(file)` asks only for identity fields (`$select`). Open and read requests omit `$select` on purpose: some personal sharing-link responses otherwise drop `@microsoft.graph.downloadUrl`, which costs a second round trip.
- The sharing-link request sends `Prefer: redeemSharingLink`, so a plain `Files.Read` token can open a link without a separate redemption call. Redemption can add the item to the user's "Shared with me", which is why it is limited to links the user opens explicitly.
- `getAccessToken` is called once per client operation; the pending promise is shared by that operation's requests and is never kept afterwards.
- The body is read into one buffer, preallocated from `Content-Length` when present (grown geometrically otherwise), with `onProgress(loaded, total)` per chunk.
- `client.metadata(file)` returns the current eTag and identity without downloading the content. `share()` never downloaded the file; only `read()` does, because a conflict needs the remote bytes.
- Not measured against live Graph; the tests assert request counts, ordering and concurrency, not wall-clock time.

## Sharing and OpenTeams

Opening a file does not grant additional people access. To create a link, make the scope and role
an explicit user choice, then call, for example:

```ts
const link = await drive.share(session.getSnapshot().file, {
	type: 'view',
	scope: 'organization',
});
```

`share` and `saveCopy` apply the same `canWrite` check as `save`: for a file the host does not
allow to write, only the existing link (`webUrl`) is available. `saveCopy` also needs the file's
`parentId`, which a file from `open`, `read` or `metadata` provides.

Organization links require an account and tenant that support them. Anonymous links grant access
to anyone possessing the URL and may be disabled by policy. Never silently fall back to anonymous
sharing when another scope is rejected. A file's `webUrl` opens the existing item for people who
already have access; copying it is different from creating a new permission-bearing sharing link.
The direct client recognizes Graph's `users` scope, but it does not implement recipient invitation
or a recipient picker. Do not present that scope alone as a complete named-person sharing flow.

OpenTeams local workspace links, OpenTeams server attachments and OneDrive links have different
storage identities. Posting a OneDrive link leaves the original on OneDrive; uploading bytes to
an OpenTeams server creates an independent attachment. The suite's connected-file Share flow uses
the cloud item's link and does not imply synchronization of an uploaded Teams copy.
See [OpenTeams integration](../teams/onedrive.md).

## Integrated Office Suite

For custom providers, authentication/transport overrides, per-format merge policies,
sharing choices and host conflict dialogs, see [Custom storage integrations](storage-integrations.md).

Before the suite entry runs, supply the same client options through the host bootstrap:

```ts
globalThis.ooxmlOneDriveOptions = {
	getAccessToken: () => microsoftSession.getGraphAccessToken(),
	canWrite: (file) => permissionService.canUpdate(file.driveId, file.itemId),
};
// Load the Office Suite entry after this configuration is installed.
```

Optional sign-in hooks connect the browser to the host's own sign-in:

```ts
globalThis.ooxmlOneDriveOptions = {
	getAccessToken: () => microsoftSession.getGraphAccessToken(),
	signIn: async () => ({ name: session.name, email: session.email }), // host sign-in UI
	signOut: async () => session.signOut(),
	account: () => session.current, // the account when the suite starts; omit when signed out
};
```

With `signIn` the browser starts signed out when `account` returns nothing, shows the host's
**Sign in** button and calls the hook; `signOut` and `account` are optional. With no `signIn`
the host is treated as already signed in (its `getAccessToken` works) and the account reads
"Microsoft account". The suite builds its provider with `createOneDriveFileProvider` (browsing,
search, sign-in state) and opens files through its own client, so the connected document keeps
the item's identity and eTag. A host that supplies its own `client` in `ooxmlOneDriveOptions`
keeps the link dialog only. That dialog takes `https://` links and nothing else for OneDrive; with
a custom provider it passes any reference on to `client.open`. A custom provider in `ooxmlCloudOptions` may add `fileProvider` (a
`CloudFileProvider`) to get the same browsing: each `CloudOpenedFile` it returns must also carry
`cloudFile: { file, bytes }`, the value its `client.open` returns, which the suite stores through
`serializeFile` and `keyOf`. Browsing against live Microsoft Graph has not been verified; the
automated check uses a Graph test double.

The suite adds a **OneDrive** entry to its workspace navigation (and a **Browse OneDrive**
button on Home). It shows the shared `<office-ui-cloud-files>` element: **Recent**, **My files**
with folders, search across the drive and a sharing-link field as the secondary path, for all four
Office formats; other files are listed but cannot be opened. The element downloads with progress
and cancel. Opening a file adds it to the library as a connected document, or reuses the library
document of the same drive item (matched by drive and item id, never duplicated). Without any
`ooxmlOneDriveOptions` or `ooxmlCloudOptions` the entry and the button are hidden, and opening a
file goes straight to the device's file picker. The browser lists the signed-in user's own drive; files shared with the user and other
drives open from their sharing link. It routes DOCX, XLSX, PPTX and VSDX through the matching real editor. Save first checkpoints
the current bytes locally, then uploads the connected item. A cloud failure retains the checkpoint
and a pending-cloud state, including after a reload. The pending label is **Saved on this device;
OneDrive save pending**. Local document commits derive pending state from content versus the
cloud baseline, including edits from assistant operations and version restoration. Changed cloud
content cannot be committed as editable content while its host permission is read-only.

The [conflict dialog](#the-conflict-dialog) is the editors' own. Its **Details** section, computed
when first expanded, lists the merge issues and which package parts changed in OneDrive and on this device since the file was opened
(`diffOpcPackages` from `ooxml-core/opc`). **Share in OneDrive** never saves first: it creates or
copies the link of the OneDrive file as it is, and says so when the latest edits are only on this
device. Reopening a document with edits that never reached OneDrive compares the stored eTag with
OneDrive's: unchanged, the edits are kept with a notice; changed, the user chooses between keeping
the edits (Save combines them) and opening the OneDrive version, which keeps the edits as a separate
" (local edits)" library file. Nothing is replaced silently.

The installed app opens `?open=<link>` launches: its manifest declares a share target (a link
shared to the app) and a `web+ooxml:` protocol handler (suite only), both of which fill that
parameter. The Open dialog is shown with the link filled in; the user confirms, which also gives a
sign-in popup the click browsers require. Only OneDrive and SharePoint https links are accepted by
default. Configure it in `ooxmlOneDriveOptions` (or `ooxmlCloudOptions`, where a custom provider
must supply `accept` to opt in):

```ts
globalThis.ooxmlOneDriveOptions = {
	getAccessToken,
	launchLinks: {
		param: 'open',
		accept: (link) => link.startsWith('https://contoso.sharepoint.com/'),
	},
	// launchLinks: false, // never open launch links
};
```

The share target maps a shared link to `open`, and a link in shared text is read from `text`;
the `web+ooxml:` handler (suite only) fills `open`. A host that renames the parameter must serve
its own manifest.

**Account > Connected services** lists the linked storage in the Office app's account menu and on
the Account page of each product's File menu, through the shared `<office-ui-connected-services>`
element. It uses the same `signIn` and `signOut` as File > Open; without `signOut` the connection
shows as managed by your organization.

The suite's native Save As downloads a separate copy; explicit cloud-copy recovery is available
from the conflict dialog. That dialog preserves both versions and offers the recovery choices
described above, including a version for each overlap where the merger can name them. Connected-file Share can copy an existing item URL without granting access or
request an explicit organization/anonymous view/edit link; for a read-only file only the
existing link is offered. A named-recipient (`users`) sharing
flow is not implemented in the suite. The suite's local profile does not replace Microsoft sign-in.
Native Open offers the host's device/OneDrive choice; native Word Share enters the suite's
sharing flow. The suite hides PowerPoint's separate collaboration Share entry so it cannot be
mistaken for OneDrive sharing. Standalone viewer packages retain their own collaboration APIs.

## Evidence and acceptance limits

Use [Testing](#testing) below for automated tests and real-account
acceptance. Test transports belong only in test fixtures; there is no checked-in simulation UI
or public mock-service export. Live account acceptance requires authorized Microsoft access.
Cloud integration does not remove any product's format fidelity limitations or prove lossless export.

## Testing

Automated tests use test-local Graph transports across Word, Excel, PowerPoint and Visio. Test
fixtures never contact Microsoft, publish sharing links or stand in for live acceptance. No
OneDrive simulation service or public mock export ships.

### Automated checks

From the repository root, with the CI version of Bun:

```sh
bun install --frozen-lockfile
bun run test -- embedding/onedrive
bun run --cwd src/core typecheck:strict
bun run build:suite
bun run preview:suite -- 8146
# In a second terminal:
bun run test:suite:onedrive
```

`test:suite:onedrive` defaults to `http://127.0.0.1:8146`; set `SUITE_URL` for another preview.
Its network fixtures are test-only. Root `bun run verify` selects checks from the changed paths;
add `--browser` when verifying editor wiring. The editors' own conflict dialog is checked in a browser by
`save-conflict.spec.ts` in `e2e/docx`, `e2e/xlsx`, `e2e/visio` and `e2e/pptx` (all five bindings), with a
test-only stand-in for Microsoft Graph behind the demos' real client. The meaningful cases: file identities and MIME
admission for all four formats; token boundaries on Graph and preauthenticated transfers; serialized
saves; revision-only conflicts; true concurrent changes; a version chosen for each overlap; cloud-copy recovery leaving the original
unchanged; pending-cloud persistence; read-only restrictions; auth errors; cancellation; and sharing
roles and scopes. Failures keep local bytes and never report a successful cloud save.

### Without your own app registration

Transport and host-wiring regression tests need no Microsoft credentials. They do not validate
OAuth, tenant policy, consent, redirect URIs, deployed CORS or interoperability with Office.

For manual API exploration, Microsoft Graph Explorer (Microsoft's own registration) can issue a
short-lived token for a test account. Sign in with that account, consent to the file scopes and
follow [Microsoft's Graph Explorer guide](https://learn.microsoft.com/en-us/graph/graph-explorer/graph-explorer-overview).
Start with a disposable native file: resolve its sharing link with `GET /shares/{encodedLink}/driveItem`,
inspect the drive, item and revision metadata, and download its bytes. Test conditional uploads and
copy creation only on disposable files, and remove test permissions afterwards. Graph Explorer's
token reflects its registration, not your consent, redirect URIs, token provider or deployed origin.
Do not copy its client ID into production or make the application borrow another tool's token.

A personal Microsoft account needs a registration configured for personal users and a delegated
`Files.ReadWrite` token, using the `consumers` or `common` authority with your own redirect (see
[personal Microsoft accounts](#personal-microsoft-accounts)). Use a disposable DOCX, XLSX, PPTX or
VSDX: resolve its link, edit it in the matching suite editor, save, then reopen it from OneDrive and
in the native Office application, checking same-item saves and conflict-copy recovery. Never put a
login hint, session state or real authorization URL in repository docs or fixtures.

### Real-service smoke check

`scripts/suite/onedrive-live-check.mjs` runs the shared core client against an authorized Graph
token. It does not sign in or bypass consent, and the token must target Microsoft Graph with the
file scopes. Build once, then pass the token and link through process-local variables, never as
arguments, in chat or in source (PowerShell 7):

```powershell
bun run build
node scripts/suite/onedrive-live-check.mjs --help
$env:OOXML_ONEDRIVE_ACCESS_TOKEN = Read-Host 'Graph access token' -MaskInput
$env:OOXML_ONEDRIVE_SHARE_URL = Read-Host 'OneDrive sharing link' -MaskInput
try {
	node scripts/suite/onedrive-live-check.mjs
} finally {
	Remove-Item Env:\OOXML_ONEDRIVE_ACCESS_TOKEN -ErrorAction SilentlyContinue
	Remove-Item Env:\OOXML_ONEDRIVE_SHARE_URL -ErrorAction SilentlyContinue
}
```

The default run resolves, downloads and parses the native document without writing it.
`--write-copy` creates a separate sibling copy, then downloads and validates that copy; the
original is not replaced. Delete the copy when the test is complete. The script never prints
access tokens, sharing URLs or temporary transfer URLs.

### Download speed

`scripts/suite/onedrive-speed-check.mjs` times one download in layers: Graph metadata, the download
host, `client.open`, the file provider, optionally Graph `/content`, and `list()` and `recent()`.
Set the token as above and either `OOXML_ONEDRIVE_PATH` (for example `Documents/deck.pptx`) or
`OOXML_ONEDRIVE_SHARE_URL`, then run `node scripts/suite/onedrive-speed-check.mjs --runs=5`. Useful
options: `--json`, `--warmup` (discard a cold first run), `--no-content`, and `--list` (prints the
names in your root or `OOXML_ONEDRIVE_FOLDER`, to find the exact path). Tokens, links and download
URLs are never printed. `bun run test:onedrive:speed` runs the same check with `--mock`, a local
imitation of Graph and the download host (`--size`, `--latency`, `--bandwidth`) that gives a
regression baseline for the library's own overhead and needs no Microsoft access. Compare medians
over several live runs, and treat an overhead within about 10% (or a few tens of milliseconds) as noise.

### Live save and merge round trip

`scripts/suite/onedrive-live-roundtrip.mjs` edits and saves a `.pptx` you own through its sharing
link, verifies the edit and the new eTag, then opens two sessions from one version, saves a
different edit from each, and checks that the conflict merges with `mergePptxSnapshots` and keeps
both edits. It needs a Graph Explorer token in an untracked `.env` (`GRAPH_TOKEN`; the root `.env`
is git-ignored), and it skips without one, so it never runs in CI:

```sh
bun run build
OOXML_ONEDRIVE_SHARE_URL='<sharing link>' node scripts/suite/onedrive-live-roundtrip.mjs --env .env
```

It keeps its edits; `--restore` uploads the original bytes at the end. The token and link are
never printed.

### Real-account acceptance

Record the account type, browser, authorized application, scopes, disposable document, observed
result and native Office reopen result. Keep tokens and capability URLs out of reports. Each
requirement below remains open until it is run against the configured service:

- **Formats:** DOCX, XLSX, PPTX and VSDX open in the right editor; a native edit saves to the same
  drive item; the matching Office application reopens the output.
- **Accounts and links:** personal and work or school OneDrive, and SharePoint-backed links, work
  with the consent and write permissions of the actual registration, under tenant and cross-tenant policy.
- **Read-only or unknown access:** restrictions apply, cloud Save is unavailable, and the original is unchanged.
- **Same content, newer eTag:** the session refreshes its baseline and retries once, without inventing a binary merge.
- **Independent changes to supported content:** both sets of changes combine into one saved file that the editor adopts.
- **Overlapping or unsupported changes:** both versions are kept, and cloud-copy, latest and local recovery stay available.
- **Cloud-copy recovery:** a separate item is created, the original remote version is unchanged, and later edits target the copy.
- **Revoked access, expired token or wrong account:** an honest failure, with local bytes and pending state retained.
- **Interrupted or canceled upload:** no false saved state; the latest revision is inspected before any deliberate retry.
- **Remote change after session creation:** record the service behavior; do not claim a lock through final commit.
- **Sharing:** view/edit and organization, users or anonymous sharing are honored or rejected by policy, with no anonymous fallback.
- **OpenTeams:** a link keeps the original item's identity; an attachment copy is presented as independent.
- **Reload and profile switch:** safe identity, baseline and pending state are kept; tokens and capability URLs stay out of storage.
- **Fidelity:** representative charts, fonts, media and embeddings are checked with the export diagnostics and compared in the Microsoft application.

These checks do not claim Microsoft coauthoring, merging of every Office feature, durable server
locks or universally lossless Office round trips.
