# Collaboration protocol

The web component supports two exclusive collaboration modes: authority-ordered ProseMirror steps, and opt-in Yjs merging through an application-owned `CollabSession`. Both use the same editor and six framework adapters. The host owns transport, authentication, persistence and export timing.

## Live demo: two windows, any framework

A session is just a name. The two panes below are separate demo apps built from different framework adapters (React and Vue) that join the session `docs-collab`: the first pane opens the sample document and hosts the session, the second joins by name and receives the document, every edit and the other person's cursor. Type in either pane.

<iframe
	src="/ooxml/docx/demo/?sample=1&room=docs-collab&name=Ada"
	title="docx-viewer session host (React)"
	loading="lazy"
	style="width: 100%; height: 640px; border: 1px solid var(--vp-c-divider); border-radius: 8px"
></iframe>

<iframe
	src="/ooxml/docx/demo-vue/?room=docs-collab&name=Grace"
	title="docx-viewer session guest (Vue)"
	loading="lazy"
	style="width: 100%; height: 640px; border: 1px solid var(--vp-c-divider); border-radius: 8px; margin-top: 1rem"
></iframe>

### Pair any two frameworks

Every demo accepts `?room=<session>`. The window that also asks for `sample=1` hosts the session; any other window with the same `room` joins it, in whichever framework it was built with. The home page [live demo](/#live-demo) has a framework picker for each window, and in two tabs you can open, for example, `/demo-angular/?sample=1&room=my-room` and `/demo-svelte/?room=my-room`.

### How the demo does it, and why it is same-browser only

The editor's protocol is transport-neutral, so the demo supplies the transport: a `BroadcastChannel` named after the session. The host window runs the in-memory reference authority (`createCollaborationAuthority`), orders everybody's step batches and broadcasts the accepted ones; a guest starts from the host's starting document and replays the accepted batches, so the framework of each window does not matter. A `BroadcastChannel` connects windows, tabs and frames of one browser profile and nothing else, the session ends when its host window closes, and nothing is persisted. For people on different machines your application must provide the transport, authority, identity and storage (see below).

There is also a [single-page demo](/demo/collaboration.html){target="_self"} with two editors in one page and a **Pause delivery** button for trying concurrent edits; add `?guest=vue` to run its second editor in another framework.

## What is and is not supported

| Supported                                                                     | Not supported                                                                               |
| ----------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------- |
| Ordered, validated ProseMirror step batches through an authority              | A hosted server, networking, authentication or persistence (the host owns these)            |
| Yjs text/formatting merging, relative cursors, comment threads and local undo | Concurrent editing of one style; merging one note, header or footer with an earlier version |
| Notes, headers, footers, page setup, section breaks and new lists, one by one | Merging, splitting, moving and distributing cells; mail merge, themes and reference tables  |
| A reference in-memory authority for tests and the local demo                  |                                                                                             |

## Yjs mode

Load the same source DOCX package in each editor, including its media, styles,
comments, notes and opaque parts. The host supplies a stable `documentId` for
that package and designates exactly one room creator. This identifier is a host
contract, not an authentication token or an automatic package checksum.

```ts
import { createCollabSession, transportProvider } from 'ooxml-core/collab';

const session = createCollabSession({
	roomId,
	provider: transportProvider({ transport }), // Application-owned transport
	user: { name: 'Ada', role: 'collaborator' },
});
if (!session.synced) {
	await new Promise<void>((resolve) => {
		const off = session.on('synced', (synced) => {
			if (synced) {
				off();
				resolve();
			}
		});
	});
}
editor.startYjsCollaboration(session, {
	documentId: sourcePackageId,
	initializeIfEmpty: designatedCreator,
});
editor.publishPresence({ name: 'Ada', color: '#2563eb' });
```

Wait for actual initial provider synchronization, rather than the grace-period
write gate, before joining. The creator seeds an empty room; other participants
adopt the existing body and page/section attributes instead of overwriting them
with a local snapshot. A mismatched document ID or room format rejects the join.
When joining throws, for this or any other reason, the editor is in no room and has the
document it had, with its undo history: it can join again or open another document. The room is
then as it was, or it has the whole document of its creator, whose next try joins that.
Joining replaces the document that was open. A person who had changed it is [told](#notices)
at that moment, but the editor does not keep the changes: a host that wants to offer a copy looks at
`dirty` and calls `save()` before it joins. What counts as a change:

- Compared are the text and its looks, pictures and tables, the page setup and colour, headers,
  footers and notes, whether Track Changes is on, the comments with their authors and whether they
  are resolved, and lists by their levels, whatever numbers they have.
- Not compared is what joining does not replace, such as the document properties, the mail merge
  and the catalog of styles.
- Nothing is said when the document is as it was opened or last saved, also after a change that was
  taken back, or when the room says the same. Content that the host or the assistant puts in with
  `replaceContent` is a change.
- For a room that was left, the document counts as it was then, if the room has all that was typed
  and deleted in it until then. What was typed or deleted out of reach of the room, and never got
  there, is told, unless the document was saved after the room was left.
- The documents are compared whole. If the room has the same change and more besides, the notice is
  given although nothing is lost. So it is when both tracked the same change, as each has its own
  author and time.

`stopCollaboration()` always leaves the room; if the content of the room cannot be read any
more, a `document-error` says so and the document that is shown stays.
An authority session and a Yjs session cannot control one editor simultaneously.

The current shared Word schema initializes `word-yjs-v3` rooms. Each modeled
direct property of a picture, note reference, field marker or break has an
independent attribute over its imported property basis. Concurrent changes to
different properties merge, including property removal; local undo retains the
other author's changes. Same-property conflicts follow Yjs ordering. Formatting
history still has one prior snapshot and author per run; complete concurrent
multi-author review attribution remains unfinished.

This changes room compatibility: the updated viewer rejects v1 and v2 rooms, and old clients reject v3 rooms. Core consumers using legacy schemas can still use matching v1/v2 rooms, with text comment authoring only. To upgrade a persisted room, export its current DOCX with the matching old client, load that package in updated clients, and let the designated creator initialize a new empty v3 room. Keep every participant on the matching schema. The binding does not rewrite a live room or migrate provider persistence automatically.

The Yjs mode uses the stable Yjs 13 binding, `y-prosemirror` 1.3.7. Root document
attributes have a separate mapping because the binding does not synchronize
them. Text, formatting and tracked revision marks travel through the body
fragment. Newly inserted PNG, JPEG, GIF, BMP and SVG picture parts use the shared
core asset routing with raw binary payloads; names are unique per client and
parts are immutable. Picture bytes remain available for undo/redo and exports
after stopping collaboration. Existing package assets remain in each editor's
matching loaded source. The host still controls export synchronization and room
persistence; this does not coordinate simultaneous saves or prove lossless export.

The Track Changes recording setting also travels through document transactions.
Toggling it updates peers, participates in local undo/redo and exports as
`w:trackRevisions`. Joining a compatible room that lacks the setting retains the
loaded package value until a participant changes it. Revision marks retain the
editing author's name and the recording transaction's UTC timestamp. Peers
retain those values rather than reattributing remote edits; client-supplied
names and clocks do not authenticate authorship or time.

Ctrl/Cmd+Z and ribbon undo use local Yjs history. Ordinary editing also keeps thread records and anchors in undoable transactions; local thread snapshots are excluded from Yjs document attributes. After stopping Yjs, its current threads become the ordinary history snapshot. History survives editor detach
and remount; disconnected views adopt changes on remount. Awareness uses relative
positions for cursor/selection mapping, with the existing localized cursor UI.
`publishPresence` updates the awareness profile and returns `null` in Yjs mode;
`leavePresence` clears the cursor. The provider transports awareness directly,
so `presence-send` and `receivePresence` remain authority-mode APIs.

`reconnectCollaboration()` restarts the Yjs provider while retaining the shared
document. `resyncCollaboration()` requests state exchange and returns `false`
when the provider cannot do so. The host can also use `session.connect()`,
`disconnect()`, `peers()`, status/sync/error subscriptions and `destroy()`.
`stopCollaboration()` detaches the Word binding and retains its current content
and new picture assets, including while unmounted; it does not destroy the
host-owned session. Destroy that session when the host leaves the room.

Read-only editors and viewer roles receive remote updates while blocking local
document writes. Client roles are advisory: enforce authorization in the server
or provider as well. A complete package bootstrap is unfinished.

### Headers, footers, page setup and tables

Both modes share headers, footers and page setup one entry at a time: the text
of each header or footer, which of them a section shows, each section break and each
setting of a section. The size
and orientation of a page count as one setting, and so does its line numbering.
Changes to different entries are all kept. Of two changes to the same entry at the
same time one stays, the same one for everybody, except in the text of a header, footer
or note: what several people write in one at once is put together letter by letter, with
the formatting and the table cells, as in the body. A header that several sections
use has one text in all of them. A new header or footer part gets a random name
(`word/header1839201746.xml`), so parts made at the same time stay apart. Undo takes
back one's own changes only: of a new paragraph in a note or header, what others wrote in it stays.
When one person changes the rows or columns of a table in a
header, footer or note while another writes in it, both are kept; of two who change its rows
at once one has their arrangement, and the text of the other's new cells is in the last cell.
An open header, footer or note stays open and shows what a co-author changed in it.

In a table without merged cells, rows and columns can be added and deleted while others edit too,
in one place at once as well. Only their own cells are put in or taken out, so what a co-author
types in the others stays. What a co-author types in an existing row, column or table at the moment
somebody deletes it is deleted with it, as in a paragraph of the body. Undoing the deletion brings
back what the deleting person saw.

When one person adds a row to a rectangular body table while another adds or deletes a column,
any editor with write access in a Yjs room can supply the missing cell. This works even after the
person who added the row leaves. If two editors fill the gap independently, the view and the saved
file omit redundant empty cells. The same applies to an empty cell in the deleted column. The room
keeps these cells so text sent late can still arrive.

If both people type into separate copies of a missing cell, the new row can stay wider than the
grid. The same can happen when a deleted column's new cell receives text. To identify its columns,
a new row needs at least one cell in its source row when the two edits meet. You can delete the
source row afterwards. Rows made in older editors lack those references. In a step session the
editor that added the row still makes the correction.

In the document body, Undo asks before removing an added row, column or table where another
person has typed. Cancel keeps the cells and leaves the undo and redo history in place. A change
to the document while the question is open cancels that undo, too. The check covers text that has
already arrived in the editor. It cannot see typing still on another device. A host calling
`WordYjsCollaboration.undo()` directly gets `false` for this case unless it supplies a callback
that can offer the user the choice to proceed.

When two people in a Yjs room delete the last rows or columns of a body table between
them, the table disappears from the editor and the saved file. Either person can choose
Undo to bring back their own cells and text. If both undo, the rows or columns return in
their original order. Everyone in the room needs an updated editor. An older version can
remove a table with no rows from the room before anyone can undo.

If the deleted ranges overlap, either person's Undo restores the shared part. For
example, if you delete rows 1 and 2 while a co-author deletes rows 2 and 3, your Undo
brings back rows 1 and 2. If your co-author also undoes, row 3 returns and row 2 appears
once. If you edit separate copies of row 2 while offline, the editor keeps both versions
when the edits differ.

You can insert a row or column beside a restored one before reconnecting. The new
row or column stays in place. If you and a co-author make different offline edits
to a restored column, the editor keeps both complete columns. Unchanged cells
in that column appear twice so the columns to their right stay aligned.

The editor updates the table grid just after Undo returns. If your code issues a column
command immediately after undoing a shared column deletion, wait one microtask
(`await Promise.resolve()`) first. Otherwise the editor can refuse the command.
Separate clicks and keystrokes already allow time for this update.

With Track Changes on, an added or deleted row and an added column are recorded
as in a document of one person.

Merging, splitting and moving cells stay off, with their reason, and so do the row and column
commands of a table with merged cells. Merging moves text from one cell to another, and what a
co-author types in the first meanwhile would be lost. Splitting leaves cells of different widths,
whose rows and columns no longer fit when two people change them at once.

An editor of an earlier version in the same session has every header, footer and note whole.
What is written there while it is writing in the same one can keep one version, as before;
whatever it writes after it has the others' text is kept, and everybody sees the same.

### Lists

In a Yjs room a list made by a paste, the list buttons, typing `1. ` or a building block is
shared with its definition: everybody sees its numbers or bullets and can save it. Each such
list has an id drawn at random between 2^30 and 2^31 - 1, again while the room or the opened file
has that one, so two people who start lists at the same time get two lists. The list keeps that id
for as long as the document is open: in the text, notes, headers, footers and text boxes, in
tracked formatting, through undo, and in what is copied and pasted within the room.

A file has small numbers instead. Saving, PDF export, `documentModel` and `document-change`
give these lists the next numbers after those of the opened file, in the order of their ids. So the
files of all who have the same lists have the same numbers. A list that could not be shared is
only in its maker's file, and moves the numbers there; and where a room holds more than 4,000 of
them, which editors do not put in one unless they were apart, who has which depends on what
reached them first. A number can be another one in the next file when somebody adds a list in
between. A list in such a model also says its id, as `roomId` in
`numberingCatalog.nums`. Leave it there when you change the model and give it back with
`applyDocumentModel` after the session: the list then goes on as the one it was. A host that saves
such a model itself uses the `LoadedDocument` that the session opened, not one of a file saved
meanwhile: there the same list can have another number, and saving refuses a model that changes a
definition of its file.

Everybody in a room opens the same file, or is given the same `documentModel`. A file saved during
the session is not the same file: it lacks the pictures deleted by then, and if one comes back with
Undo, whoever opened that file to join cannot save. The lists it has
then are not sent, and keep their numbers. A list the creator of the room made since goes to
the others. Whoever joins a room takes its lists: a list made before joining that is not in the
opened document is left out, as is the text it was made for. A building block made from such text
leaves its list out when it is inserted, and the editor says that something is missing. The person
who makes a list that cannot be shared, because the room has its most lists or the list is too
large, is [told](#notices) so. So are the others, who see those paragraphs without numbers or
bullets, and whose files have them in no list.

The same goes for any paragraph whose list nobody defined. It is saved with the number 0, which is
no list, as another list could get its number in the file. Only what the opened file itself names
without a definition is saved as it was, and no list of the room gets that number. The one
exception is a file that version 3.0.0 saved from this room: what it names is a list the room
defines, and is shown and saved as that. Pasting text leaves out a list that is not defined
here, also when it was cut from the same document. A paragraph that is dragged within the body, or
within one header, footer or note, stays in its list.

A definition does not change once it is in the room: an entry of the shared data (`docx:lists`)
has the whole definition in its key. Deleting an entry, which no editor does, changes nothing for
those who have the list. Whoever joins after that sees no numbers or bullets in those paragraphs,
and saves them as paragraphs that are in no list. An editor that is broken or means harm can give
a second definition for an id, and so can two people who were apart and drew the same one, a chance of
one in a thousand million. All editors then use the one whose key sorts first, also those that
join later, and no paragraph is changed. If that entry is deleted again, those who were there keep
it, and those who join later get the other one.

Versions of `ooxml-core` up to 3.0.0 do not know shared lists, but can be in the same room. A person with such
a version sees the lists of others as paragraphs without numbers or bullets. A file they save names
those lists by their long ids, without a definition; the ids fit a signed 32-bit integer. A list
they make has a small number and a definition in their editor only: the others see no numbers or
bullets there, and save the paragraphs as in no list. For lists in a room, everybody needs the
current version.

Every heading follows the list that was chosen for it last, for everybody. Headings that a new
list does not number keep the one they have, so two headings can have two lists. When two people
choose lists for the same headings at one time, one of the two lists wins for all of them. A
list style, such as List Number, keeps the first list it got.

A picture bullet reaches the others as the character beside it. Undoing the list leaves its
definition in the room. A definition from a co-author's editor is checked (known fields,
within bounds, at most 2,000 lists) and left out when it is none. In authority-step mode
definitions are not shared: a list made there shows its marker only in the editor that made
it. The others save its paragraphs as in no list, or as in a list of their own that has the same
number.

### Moved paragraphs

A paragraph that is dragged in a Yjs room is taken out and put in again, as cutting and
pasting does. What others type in the paragraphs around it at the same time stays where
they typed it. What they type in the dragged paragraph itself before the move reaches
them is lost. A paragraph that two people move at the same time is there twice, whole.
One that somebody moves while another deletes it stays, in its new place. Sorting places
most of the selected paragraphs anew, so it counts as moving them; moving a heading up or
down in the Outline view moves the part with fewer paragraphs of the two that change places. A copy
leaves its source as it is, wherever the copy is put.
In a table cell a dragged paragraph is still written as a change of the text in its place,
so two people who do that at once can mix letters of two paragraphs.

### Notices

When something in a shared document is not what a person would expect, the editor says so in a bar
under the ribbon and fires `document-warning`. The event is cancelable:
`event.preventDefault()` keeps the bar away, for a host that shows the text itself. These are the
notices, by the constants that `ooxml-core/collab` exports for their English text:

| Constant                    | Said to                                                                                                        | When                                                                                                   |
| --------------------------- | -------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------ |
| `LEFT_OUT_MESSAGE`          | Everybody whose editor left out content of a co-author                                                         | Once in a session, and once more when the file is saved without it                                     |
| `DRAWINGS_AS_TEXT_MESSAGE`  | A person who saves a file that cannot hold a drawing of a co-author                                            | Once for a file                                                                                        |
| `LIST_NOT_SHARED_MESSAGE`   | The person who made a list that cannot be shared                                                               | Once in a session                                                                                      |
| `LIST_NOT_RECEIVED_MESSAGE` | The others, who have paragraphs in a list without its definition                                               | Once in a session, after 10 to 20 seconds in a room that is in reach. One that comes late is no notice |
| `CHANGES_REPLACED_MESSAGE`  | A person who joins with changes that the document of the room does not have; what counts is [above](#yjs-mode) | At once on joining, also when a creator tries again and joins the room of the first try                |

The detail of the event is the text in the language of the editor; a save can say the first two in
one event. To act on one of them:

```ts
import { CHANGES_REPLACED_MESSAGE } from 'ooxml-core/collab';
import { translateCollabText } from 'ooxml-core/i18n';

editor.addEventListener('document-warning', (event) => {
	if (event.detail !== translateCollabText(CHANGES_REPLACED_MESSAGE, editor.locale)) return;
	event.preventDefault();
	offerEarlierVersion(event.detail); // Yours.
});
```

### Values that are checked

What a co-author's editor sends is checked, in the body as in a note, header, footer or
page setup. A value the document cannot hold is left out of the model, and with it of
what you save or print, and the editor [says so](#notices). The value itself stays in the
shared document. Themes, styles, mail merge settings and page setup are checked the same way: what is
no color, font, format or setting stays as the document had it before, a section break that ends at a
table is left out, and a document always keeps one section. A header or footer whose part has a name
that no part of a file can have, or that another part has, is saved under a free name with its text.
A picture whose image never arrives is saved as its text.

The shape, the text box and the look of a drawing are also checked before the page draws them.
A drawing is drawn without a fill, line, effect, path or group member that cannot be read, a
picture without a border, effect, crop, outline or turn that cannot be read, and legacy WordArt
without a text that is longer than a file can hold. A drawing whose shape is no shape is not
drawn or saved, and neither is ink without strokes. The data of a chart and of SmartArt are not
checked field by field: a save that they would stop writes the drawing as its text.

Editors of an earlier version can stay in the room, but they know these lists only
whole. What such an editor changes in one replaces the whole list as it last saw it: a
change that somebody else made to another entry at the same time can be lost. Use one
version in a room to keep both.

New Yjs rooms also share comment anchors, replies, resolution and deletion through
the existing review pane. The creator seeds the loaded comments. Each comment has
independent text attributes, element-relative ranges and a record; concurrent replies retain their own
IDs. Resolution uses Yjs map conflict ordering. Deleting a root hides its replies,
including replies written concurrently while offline. Undo restores the root and
its anchor together and reveals surviving replies; each author's undo retains
other authors' operations. Export snapshots the latest shared threads even while
the editor is detached.

V3 rooms carry an `inline-relative-v1` comment capability in their Word identity map. Pictures, breaks, note references and field markers retain independent anchors through concurrent additions, deletions, neighboring text edits and local undo. Imported anchors seed these ranges when a new room is created. Commenting on a result or marker of a balanced complex field covers the complete field, matching the recorded native Word behavior. Matching legacy rooms retain their `independent-v1` text-only capability.
Compatible rooms without it keep their loaded comments and disable comment editing.
Create a new room from a canonical saved snapshot to upgrade; do not change the
capability on a live room. Authority-step mode does not synchronize comment
metadata, so its comment editing remains disabled. These client behaviors do not
provide server authorization, durable persistence, notifications and task assignment. A mention
(`customization.people`) is the person's name in the comment, with a link to their mail address
where the host gives one: nobody is notified.

Try the [Yjs two-peer demo](/demo/collaboration.html?mode=yjs){target="_self"}.
Its Pause delivery, Reconnect providers and Resync providers actions exercise
in-memory recovery. It provides no production networking or durable storage.

## The `collaboration` property

For the common case, `<docx-editor>` takes the same declarative embedding contract as the Excel, PowerPoint and Visio editors (`CollaborationOptions` in `ooxml-core/collab`; the Word aliases are `DocxCollaborationOptions` and `DocxCollaborationState`). It is a thin layer over the Yjs mode above, so you do not create a session, wait for it or choose a `documentId` yourself:

```ts
editor.collaboration = {
	roomId: 'q3-report',
	serverUrl: 'wss://example.com/collab',
	user: { name: 'Ada' },
	intent: 'create',
};
editor.addEventListener('collaboration-change', (event) => render(event.detail)); // { active, roomId, status, synced, people }
editor.collaboration = null; // or editor.stopCollaboration()
```

- The transport is the first of `session` (yours, never destroyed by the editor), `provider`, `serverUrl`, else a BroadcastChannel between tabs of one browser. A session the editor opens itself is destroyed when it leaves.
- `user.name` defaults to `reviewAuthor`; a `user.role` of `viewer` blocks local edits (advisory, as above).
- `collaborationState` and `collaboration-change` report any Yjs binding, including one started with `startYjsCollaboration`. `reconnectCollaboration()` restarts the connection. Failures arrive as `document-error`.
- `stopCollaboration()` without an argument also clears the property. The authority-mode `discardPending` argument is unchanged.
- Loading or replacing the document leaves the room first and rejoins afterwards (the imperative API still throws "Stop collaboration before replacing the document."). Joining waits until a document is mounted and not loading.

Honest limits:

- The room name is the Word `documentId`. Nothing checks that every window loaded the same source package; that stays your contract.
- **Two creators race.** With the default `intent: 'create'` a window seeds an empty room. Windows that open one empty room at the same moment each seed it and the room ends up holding both bodies. Give exactly one window `create` and the others `intent: 'join'`, which never seeds and reports `document-error` if the room is still empty after it synced.
- A creator waits for the first exchange with the room, or for the write gate to open (a few seconds) when it is alone on a serverless mesh; in that second case it seeds without having seen the room, so a slow server whose content arrives later is seeded twice. Use a server or `join` when that matters.
- After a leave and rejoin around a load, a host-owned `session` keeps the room's earlier content, which wins over the newly loaded document; an editor-owned session starts fresh.
- Word's Yjs layer still shares the body only (see above), and this does not add server authorization or persistence.

## Loading collaboration only when a document is shared

Collaboration brings Yjs, y-prosemirror, `prosemirror-collab` and `ooxml-core/collab` with it. `ooxml-ui/docx` loads them with the editor, so `startCollaboration` and `startYjsCollaboration` work at once, as above. A host that would rather not download them for a document nobody shares imports `ooxml-ui/docx/editor` instead: the same `<docx-editor>`, with that code loaded on demand.

```ts
import { prepareDocxCollaboration, registerDocxEditor } from 'ooxml-ui/docx/editor';

registerDocxEditor();
// ... later, when the user shares:
await prepareDocxCollaboration();
editor.startYjsCollaboration(session, { documentId: sourcePackageId });
```

The `collaboration` property needs no preparation: it loads the code before it joins, so its first `collaboration-change` comes once the code has arrived. Calling `startCollaboration` or `startYjsCollaboration` from `ooxml-ui/docx/editor` before `prepareDocxCollaboration()` resolved throws an error saying so. See [`ooxml-core/collab/light`](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/collab.md) for the part of the collaboration area that loads without Yjs.

## Protocol

The web component exposes `startCollaboration`, `getPendingCollaboration`, `receiveCollaboration`, and `stopCollaboration`. Hosts can use `createCollaborationAuthority(model, options)` to create the in-memory reference authority with the same schema and model conversion as the editor.

## Client and host flow

All participants editing the same document use the same `sessionId`; every editor incarnation uses a unique `clientId`. Reusing a client ID can make peers mistake each other's steps for acknowledgements. All participants must use the same schema and starting document. To join an existing authority, initialize the client with its current version and canonical document:

```ts
const client = new CollaborationClient({ sessionId, clientId, version: currentVersion });
const state = EditorState.create({ doc: canonicalDoc, plugins: [history(), client.plugin] });
```

For the custom element, call `editor.startCollaboration({ sessionId, clientId, version })` after loading the matching model snapshot. Keep each receiver mounted while it participates: `receiveCollaboration` applies through the live editor view. Listen for `collaboration-send`; submit each `StepBatch` to the authority and deliver its accepted batch to every editor with `receiveCollaboration(batch)`. Rejections such as `stale`, `out-of-order`, or `wrong-session` should trigger host-level recovery rather than being silently dropped.

After local transactions, call `client.createPendingBatch(state)`. It returns `null` when there are no unconfirmed steps, and otherwise returns an immutable envelope. Keep retrying that exact envelope until the authority accepts it; do not start another request while it is in flight. The method returns the same envelope until its matching accepted batch is received, or until nothing of it has a place in the document any more: an authority rejects a batch whose text was all typed in what somebody else deleted (`rebase-conflict`), and once that deletion is received the client goes on with what was typed since. Of a batch that lost only a part, the authority commits the rest.

The host submits the envelope to its authority and relays the accepted `batch` to every participant, including the sender. The `version` on an accepted batch is the authority version immediately before the batch's steps. Participants pass the envelope to `client.receive(state, batch)`. On `applied`, dispatch the returned transaction through the editor's usual state-update path. This lets ordinary model updates, status events, and save behavior run for remote changes too. Applying remote batches does not consult the view's read-only setting; that setting blocks local edits only.

Relay each step as it is. A step that sets the comments, notes, headers or footers holds the whole list, an `own` field naming the entries it changed and a `from` field with the text that those notes, headers and footers had before. Editors need `own` to put back what another author's list, written at the same time, left out, and `from` to put together what two authors wrote in one text. An authority that rebuilds steps should keep both (`CollaborationAuthority` does). Without them, crossing changes can still be lost.

The protocol accepts at most 500 steps and 1,000,000 serialized JSON characters per batch. `createPendingBatch` sends more than that, after a long time without a connection, as several batches, one after the other; one step that is longer by itself cannot be sent. The reference `CollaborationAuthority` is an in-memory ordering and rebase implementation. It accepts current-version requests and maps stale requests through intervening accepted steps. Its default history retains 2,000 steps, and it caches 5,000 request acknowledgements for retries. A stale request older than retained history is rejected; a future version is rejected as out of order. The client remembers the most recent 1,000 received batch IDs to ignore duplicates. Hosts should provide catch-up or reload from their canonical snapshot after a gap, expired version, or rejected oversized batch.

## Presence

`PresenceClient` provides a separate transient channel for peer names, colors, cursors, and selections. It does not use or change the document step stream. Add its `.plugin` beside the collaboration plugin. `publish(state, { name, color })` returns a message for the host transport, or `null` while local document steps are still awaiting acknowledgement. `leave(state)` returns a removal message. After receiving a message, dispatch the transaction from `receive(state, message)` when its status is `applied`; ignore `duplicate` and recover from `stale`, `out-of-order`, or `wrong-session` according to the host policy.

Presence messages carry the shared session ID, sender client ID, committed collaboration version, and a monotonically increasing sequence per sender. Relay messages in order and republish after edit acknowledgement; positions are defined against the message's committed version. The plugin maps existing cursors and selections through subsequent document transactions, including edits received while the editor is read-only. It accepts names up to 80 printable characters, colors from `PRESENCE_PALETTE`, and at most 100 visible peers. Hosts should rate-limit and expire disconnected peers in their transport layer. Presence is not persisted, authenticated, or included in DOCX export.

## Stable identities

For the shared custom element, presence is enabled by `startCollaboration`:

```ts
import { PRESENCE_PALETTE } from 'docx-vanilla-viewer';

editor.addEventListener('presence-send', (event) => {
	transport.sendPresence(event.detail); // Application-owned transport
});
editor.publishPresence({ name: 'Ada', color: PRESENCE_PALETTE[0] });
// Incoming messages: editor.receivePresence(message)
// Explicit departure: editor.leavePresence()
```

The element republishes its stored profile after selection changes and edit
acknowledgements. It returns `out-of-order` for incoming selection positions while
local edits are pending; the host can request fresh presence after synchronization.
Leave messages contain no positions and can remove a peer at a different document
version, while still enforcing session and sender-sequence checks.

Paragraph and table IDs are document content and travel in ProseMirror steps. For local transactions, use `repairCollaborativeDocumentIds(state, clientId, idGenerator)` instead of the non-collaborative ID repair helper. Create `idGenerator` once with `createCollaborationIdGenerator(clientId)` and reuse it for that editor's lifetime; this prevents ID reuse after deletion and namespaces locally inserted table, cell, and paragraph IDs. The host must assign a distinct client ID to every live editor incarnation; the session ID and client ID are protocol identifiers, not credentials.

`stopCollaboration()` requires the pending edits to be acknowledged. If the host intentionally abandons them, call `stopCollaboration(true)` to explicitly discard the local transport queue. Disconnection or unmounting should not be treated as acknowledgement; retain the canonical snapshot/version and resume or recover through the host's transport policy.

## Authority responsibilities and limits

The application host owns transport, authentication and authorization, durable storage, snapshot distribution, client identity, reconnect policy, and export timing. The in-memory authority is useful for tests and a local demo, not as a multi-process or production server. DOCX export should use a canonical, sufficiently synchronized model if the application needs shared-save semantics; this library does not coordinate file locks or simultaneous exports. A host that saves a model it built itself from `CollaborationAuthority.doc` or `WordYjsCollaboration` passes it through `withOwnMarkup(model, ownMarkup(startingModel))` from `ooxml-core/docx/ui` first, as the editor does: markup that saving copies as it is stays only where the starting document had it. So someone who joins a document that its host made with Compare saves the SmartArt and unknown objects that the comparison brought in as their text, and an equation that holds more than a formula, such as a link, as its text; the host's own file keeps them. Remote peers receive only schema-supported ProseMirror steps, and the authority validates those steps before accepting them. Of the structural table commands only adding a row works during collaboration, because the others replace the table as a whole; granular cell-level transactions are needed before enabling them safely.

Supported inline picture, break and note links are carried by run attributes,
so importing or editing them does not depend on element marks that Yjs drops.
The Link dialog reads and edits these targets through the same core commands
as ordinary text links. Retargeting and removal are synchronized and support
local author undo; shared picture media remains available in DOCX exports.
Equation links and hyperlink revision attribution remain outside this support.
