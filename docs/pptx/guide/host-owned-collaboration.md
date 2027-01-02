---
title: Host-owned collaboration
description: Supply an existing Yjs document, awareness and synchronization state without giving the viewer ownership of the transport.
---

# Host-owned collaboration

Use `collaboration.externalSession` when your application already owns authentication,
a Yjs provider, offline storage or a shared connection. React, Vue, Angular, Svelte and
Vanilla accept the same contract. The viewer handles its slide schema and presence;
the host handles connecting, reconnecting, authorization and resource lifetime.

```ts
import type { CollaborationConfig, ExternalCollaborationSession } from 'pptx-react-viewer';

// These resources and the store belong to your application, not to a viewer mount.
const session: ExternalCollaborationSession = {
	doc: hostDocument,
	awareness: hostAwareness,
	getSnapshot: () => connectionStore.getSnapshot(),
	subscribe: (listener) => connectionStore.subscribe(listener),
};

const collaboration: CollaborationConfig = {
	roomId: 'presentation-123',
	serverUrl: '', // Required by the shared config, but unused for an external session.
	userName: 'Alice',
	sessionIntent: 'join',
	externalSession: session,
};
```

Import the types from the package for your framework. Pass `collaboration` to its
usual viewer prop or option. The document must be a real `Y.Doc`; the awareness must
belong to that document. Keep the session object stable and notify subscribers when
`status` or `synced` changes. A subscription returns an unsubscribe function.

The host and viewer must resolve the same Yjs runtime. The viewer leaves Yjs external
to its bundle and declares it as an optional peer. Install `yjs` in the application
for either built-in or host-owned collaboration:

```sh
npm install yjs
```

Ordinary viewing and editing without collaboration do not require this peer. The
host also installs its chosen provider and awareness implementation. Deduplicate
Yjs if your dependency tree contains multiple versions: types from separate runtime
copies cannot safely be mixed.

## Checking unpublished edits before saving

Import `tryRebaseSlides` from `ooxml-core/pptx/editor/render/collaboration-reconcile` to check edits to existing slides and shapes. Pass the slides you read, your edited copy, and the current room slides, in that order. Unlike `rebaseSlides`, this check does not return a deck when it cannot verify both edits.

- `status: 'merged'` gives `slides`, including for a no-op. Separate fields can change independently. Within one text run with unchanged formatting, independent word edits can also merge.
- `status: 'conflict'` names the first `slideId`, optional `elementId` and `field` to review. Nested fields and changes to multiple rich text runs are checked as whole fields, so even compatible changes can require review.
- `status: 'unsupported'` means identity or order is ambiguous, an element changed type, or the inputs could not be read. Editor IDs can be reused by position after a reload. Each slide must also have a unique native `slideId`, and each top-level shape a unique native `shapeId` within its slide. Both sets of IDs must match in order across all three snapshots. If new objects lack native IDs, save and reopen before taking the base snapshot.

This checks slide data, not package parts or Yjs history. Use snapshots of the same deck. Before writing, check that the room has not changed since the read; if it has, rerun the check with the newer room. The function neither locks nor writes the room.

## Keeping original pictures in the PPTX

If every participant has a copy of the backing package, import `createPackageCollaboration` from `ooxml-core/pptx/editor/render/collaboration-sync`. Create one instance per load with `createPackageCollaboration(fileBytes, path => handler.getImageData(path))`, using the handler that loaded those bytes. This is an opt-in alternative to uploading original raster pictures to the room. It does not require an immutable-base overlay.

1. Before initializing an **empty** room, call `media.prepareSeed(slides, budgetBytes)` on the loaded slides, edited or not. Pass the returned slides to `writeSlidesToYDoc`. Unedited pictures and backgrounds, including a layout or master picture that many slides show, are shared by their package path. If the result is `'unsupported-media'` or `'size-limit'`, do not seed. The budget covers every picture the prepared slides carry inline, both kept data URLs and converted local URLs, but not the rest of the encoded document. Check your transport limit separately.
2. In React, Vue, Svelte, Angular and Vanilla, pass `packageBackedMedia: true` alongside `externalSession`. The viewer waits for the host's seed and draws the path-only pictures and backgrounds on the canvas and slide rail. Pass the same backing PPTX as the host's `content` or `source` when creating, joining, or restoring the room. In Vanilla, either load it before `startCollaboration`, or await `startCollaboration` and attach it with `loadFile` or `loadUrl`. While that session is active, those methods load the original package without replacing or publishing its slides. Keep the backing file separate from later exports. Leave the room before opening a different presentation.
3. For custom rendering outside the built-in surfaces, call `await media.resolveDisplay(roomSlides)`, or create one `media.bindDisplay(render)` per surface. Call the binding's `show(roomSlides)` on model changes and `dispose()` on reload or unmount; it ignores obsolete results. Surfaces on the same instance share in-flight reads and cache misses. `media.project(roomSlides)` is synchronous and only uses already cached results; it never starts a read. Keep the original room slides for editing and saving.

Use this only when all clients support this convention. A joining client needs matching media parts at the original paths, in any package folder. In room slides, `backgroundImagePath` stands in for the background picture. A load records `packageFingerprint` on every slide and on each element whose picture paths it set: a digest of the names, CRC-32 values and sizes of the package's picture parts. It is plain data, so edits, undo, `structuredClone`, worker messages and JSON keep it. A path is trusted only when the fingerprint beside it matches `fileBytes` and the part exists. A save keeps the fingerprint valid unless it adds, removes or rewrites a picture part. Deleting the last picture that shows a part removes that part from the saved file. After such a save, seed with the file you loaded or load the saved file again. Pictures from another deck, such as slides that `mergePresentation` adds or pasted elements, keep that deck's fingerprint. They keep their inline data, and `preparePackageSlides` returns `'unsupported-media'` when such a picture has only a path or a page-local URL. Like the ZIP directory, the fingerprint tells parts apart by CRC-32 and size, not by a cryptographic digest of their bytes. A matching path is trusted as it stands, so an edit must drop it. Apply background edits with `mergeSlidePatch` from `ooxml-core/pptx/editor/render/slide-background-patch` or the built-in background patches, which drop the path when the picture is replaced or removed. Replace a picture with `replacePicturePatch` from `ooxml-core/pptx`, which drops its paths and sets `imageDataEdited`. After a deletion and save, undo in the deck that is still open reconnects ordinary slide pictures: it keeps their parts, which the saved file leaves out. It does not restore a deleted notes part's artwork or missing media bytes. Local picture bullets require an asynchronous upload and return `'unsupported-media'`. For PDF export, pass the room slides and `loadImage: path => handler.getMediaArrayBuffer(path)`, including for notes pages and backgrounds. The print renderer needs bytes, not display URLs.

## Sharing only changes to an immutable PPTX

When every peer already has the same package, the optional overlay keeps the original
slide XML, pictures and text out of the provider document. React, Vue, Svelte, Angular and
Vanilla use the existing `externalSession` contract. No ordinary room changes format.

```ts
import { openPptxOverlay } from 'ooxml-core/pptx/editor/render/collaboration-overlay';

// Provision once, or restore a synchronized overlay room from storage before joining.
const overlay = await openPptxOverlay({
	source, // immutable Uint8Array, also passed to the viewer
	room, // dedicated host Y.Doc, not the document from a legacy session
	initialize: provisioning,
	onError: stopEditingAndOfferRecovery,
});
// Connect the provider to room with overlay.awareness. Only the viewer gets overlay.doc.
const collaboration = {
	roomId,
	serverUrl: '',
	userName,
	sessionIntent: 'join' as const,
	externalSession: overlay.session(connectionStore),
};
// After unmounting the viewer, flushing changes and disconnecting the provider:
overlay.destroy();
```

Persist **room** and pin **source** separately. Do not replace the base on export. Every
peer reconstructs a full local document, so this trades additional local parsing for smaller
shared state. The package and serialized seed must match exactly; pin the import version
and refuse the session on a mismatch. Pictures and backgrounds are decoded into data URLs in
the local seed, not page-local object URLs. They count toward the 32 MiB serialized seed
limit, not the room's edit budget. This does not change how newly inserted media is shared.

Each client saves chart copies into its own package. If one collaborator deletes the
source slide while another pastes its chart, the next save can still resolve the chart
from the original deck. Keep the same base file for every participant. The room alone
cannot supply a missing source chart or embedded object.

Use only one live overlay per `room` object. Two editors backed by the same object would
reuse the same Yjs client ID. Give each concurrent editor its own synchronized `Y.Doc`.

The room is an append-only log, not a bound on eventual size. Provision exclusively, restore
before admitting clients, and coordinate a new base and room before reaching the edit budget.
A single operation (such as moving a complex slide) can still be large. Check `overlay.error`
before reporting a save. If opening fails, do not silently switch an active room to file edits.

## Using the shared collaboration contract

Word, Excel and Visio take one `collaboration` option shape from `ooxml-core/collab`
(`CollaborationOptions`: `roomId`, `serverUrl`, `provider`, `session`, `user`, `intent`). PowerPoint accepts
the same shape in its `collaboration` prop alongside its own `CollaborationConfig`, so a host
embedding several products can hand them all one session:

```ts
import { createCollabSession, transportProvider } from 'ooxml-core/collab';

const session = createCollabSession({ roomId, provider: transportProvider({ transport }), user });
// <PowerPointViewer collaboration={{ session, user: { name: 'Ada' }, intent: 'join' }} />
```

- `session` is borrowed: it becomes the `externalSession`, and the viewer never destroys it. The
  host creates, connects and destroys it. `roomId` defaults to the session's room.
- `user.name`, `color`, `avatar` and `role` map to `userName`, `userColor`, `userAvatar` and
  `role`; `intent` maps to `sessionIntent`. Explicit legacy fields win when both are set.
- Every binding runs the same `resolveCollaborationConfig` (from `ooxml-ui/pptx`) where it reads the
  prop, so they behave identically. A legacy `CollaborationConfig` is returned unchanged.

Without a `session`, the same options also cover the cases a host does not want to build a session for:

```ts
// Your own transport: the viewer opens and destroys the session around it.
collaboration = { roomId, provider: transportProvider({ transport }), user: { name: 'Ada' } };
// No server: tabs and windows of this browser share over a BroadcastChannel.
collaboration = { roomId, user: { name: 'Ada' } };
```

The transport is chosen in the shared order: `session` (borrowed, never destroyed) > `provider` > `serverUrl` > BroadcastChannel. For `provider` and the BroadcastChannel room the viewer calls `openCollaborationSession` (the `ooxml-core/collab` runtime is imported only then, sharing the one Yjs copy), presents the session through the same borrowed-session path a host `session` takes, and destroys it on stop, unmount or when the config changes. The session is writable once it syncs, or after the grace period for a lone peer on a mesh; `intent: 'join'` still waits for the room's deck, and `role: 'viewer'` stays read-only. The state reports `connecting` while the session opens and `error` for an invalid room name or a browser without BroadcastChannel.

A legacy `CollaborationConfig` keeps its transports: `serverUrl` selects y-websocket, and `transport: 'webrtc'` or a blank `serverUrl` selects serverless y-webrtc (which also syncs same-browser tabs). Only shared-contract input that names no `serverUrl` or `transport` uses the BroadcastChannel room. The viewer's presence and the session's identity heartbeat share the awareness `presence` field; the viewer keeps its slide and cursor payload across heartbeats, so remote cursors keep showing.

## Reporting the shared state

Every binding reports the same `CollaborationState` Word, Excel and Visio report (`active`, `roomId`,
`status`, `synced`, `people`, the local person flagged `self`; type from `ooxml-core/collab`, also
re-exported by each package). It fires when a session starts or stops (the off state, `status: 'off'`)
and when the status, the synced flag or the people change, for host-owned and viewer-owned sessions
alike, and never repeats an unchanged state:

| Binding | Notification                                                 |
| ------- | ------------------------------------------------------------ |
| React   | `onCollaborationChange` prop                                 |
| Vue     | `collaboration-change` event                                 |
| Angular | `collaborationChange` output                                 |
| Svelte  | `oncollaborationchange` callback prop                        |
| Vanilla | `onCollaborationChange` option and `getCollaborationState()` |

Vanilla keeps `onCollaborationStatus` and `getCollaborationStatus()` for the raw connection status.

## Readiness is the host's decision

`getSnapshot()` returns `{ status, synced }`. Status is `connecting`, `connected`,
`disconnected` or `error`. `synced` means the authoritative document is available and
the viewer may publish edits. It is independent of network status:

- Keep `synced: false` while loading or hydrating the shared document. No timeout
  enables writes on the host's behalf.
- Set `synced: true` after initial synchronization. Existing room slides are adopted
  before any local bootstrap deck can be published.
- Keep it true during an offline period if edits may queue in the host's Yjs provider.
- Set it false to make the editor read-only and suspend durable write-back during
  a new sync. Editing resumes after the authoritative room state is adopted.

Accepted inline text and gesture previews are written to the borrowed document
synchronously, so a later readiness change cannot discard a queued final keystroke.
The host provider can still batch network traffic. An active text edit closes when
readiness is revoked; resuming adopts the authoritative room instead of replaying a
stale local draft.

Use `sessionIntent: 'create'` for the participant allowed to seed an ordinary empty room, and
`'join'` for participants whose startup deck must not seed it. In a package-backed room the host
prepares the seed regardless of intent. File > Open is an intentional document replacement,
not a way to attach the backing package. Use the host loading steps [above](#keeping-original-pictures-in-the-pptx).
Coordinate room creation in the host; this is not server-side authorization or an election protocol.

## Ownership and persistence

The viewer never creates a second provider, disconnects the host provider, or destroys
the supplied document or awareness. On unmount it removes its listeners and restores
only the presence field it still owns. Unrelated awareness fields and later host writes
are preserved. Use one active slide-presence writer per awareness instance.

The host may persist Yjs updates directly. Alternatively, designate one participant
with `role: 'owner'` and `onWriteBack(bytes)` to receive debounced PPTX snapshots, using
the same source PPTX and save options as the editor. Pending and in-flight snapshots
are cancelled if the session leaves or the host revokes readiness. Writer election remains the host's
responsibility. Return a promise from `onWriteBack` to acknowledge storage: the viewer reports `saving`, `saved` or `failed` in `collaborationState.writeBack` (owners only), serialises writes (one in flight, later changes coalesce into one follow-up) and retries a rejection as `writeBackRetry` (`{ attempts, baseDelayMs?, maxDelayMs? }`) says; a plain return counts as acknowledged at once. A pending write-back is flushed on `pagehide` and when the page turns hidden. Browsers do not wait for asynchronous work when a page unloads, so a write that needs a network round trip can still be lost on close. A host whose `write` must survive a close should send the bytes with `navigator.sendBeacon(url, bytes)` or `fetch(url, { method: 'PUT', body: bytes, keepalive: true })`, which the browser completes after the page is gone (keepalive bodies are capped at about 64 KiB, so a large document may still not make it).
An active session with `role: 'viewer'` makes the editor read-only
and blocks publication, for both built-in and host-owned collaboration. The server
must enforce access control independently.

## Integration boundaries

With a regular external session (without an overlay), only session ownership changes.
The viewer owns `pptx:slides`, `pptx:assets`, `pptx:media` and `pptx:parts` and their nested Yjs types.
The room carries the bytes of the pictures and media the slides embed (`pptx:media`, at most
16 MiB per room, 128 KiB in a peer-to-peer room), so a participant without the file still sees them.
They also get the layouts the slides use, with their masters and themes, and the parts of charts
and embedded files through `pptx:parts` from somebody who has them, within the same limit. Give all
participants the same source PPTX when nobody who has it may be in the room, and for the layouts
that no slide uses. A layout that is too large or has an embedded object is not shared: a
participant without it saves their copy on another layout, with a notice, and a write-back by such
an owner fails, since it would change the slide for everybody. Other application data can occupy separate Yjs keys. Do not independently reconcile complete slide snapshots from the host.

Files inserted during the session, and what an element pasted from another presentation brings
along (a chart's workbook, for example), count against the same budget. A file that no longer fits
stays with the person who added it: the slide carries a `COLLABORATION_MEDIA_UNSENT` warning there
and `COLLABORATION_MEDIA_WITHHELD` for everyone else, and the viewer says so. A paste leaves out
what does not fit for everyone, and its notice names it. With `storeMedia` only what the room itself
holds counts: a file your storage keeps is a reference and costs nothing, but the parts of a pasted
element stay in the room and are never handed to `storeMedia`. The custom style of a pasted table is
not part of the room: only the person who pasted has it, and a notice says so.

Check the host's message and persistence limits against representative decks, including
the initial document update and `Y.encodeStateAsUpdate(doc)` after editing. A compressed
PPTX file's size is not its Yjs snapshot size: the shared schema also carries parsed XML,
shape/group metadata and asset payloads. Moving images out of the document alone may
not be sufficient. This session API does not add transport chunking or change host limits.

It does not add comments-backend integration, a new local-only undo implementation,
or synchronization for every deck-level field. Validate those workflows separately
before exposing them in a collaborative product. A native PowerPoint reopen is also
a separate fidelity check from two browser peers converging.

### Mixed versions in one room {#mixed-versions}

Update every participant before people paste between presentations. A picture, chart, SmartArt
diagram, clip or embedded object pasted from another presentation carries its own parts in the
room. Version 3.0.0 does not know them: a participant who still has it cannot save while such an
element is on a slide. Saving works again once the element is deleted or that participant has the
new version. The same goes for an owner whose `onWriteBack` stores the deck, so update that client
first.

### Media in the host's storage {#host-stored-media}

A host that already stores files can keep new pictures and media out of the room. Configure the
room's document before the viewer writes to it:

```ts
import { configureCollaborationMedia } from 'ooxml-core/pptx/editor/render/collaboration-sync';

configureCollaborationMedia(doc, {
	// Called once per new file this page shares. Return the reference to keep, or
	// undefined to put the bytes in the room as before.
	storeMedia: async ({ bytes, type }) => (await uploadFile(bytes, type)).id,
	// Called on every participant that shows the file. Any participant can write any reference
	// into the room: check that the file was stored for this room or deck, and that this user
	// may read it.
	loadMedia: async (reference) =>
		new Uint8Array(await (await downloadFile(reference)).arrayBuffer()),
	// Optional: display room media through data: URLs rather than blob: URLs.
	preferDataUrls: true,
});
```

The room then holds `{ t: <MIME type>, r: <reference>, n: <size> }` for each new file instead of
its bytes, and the reference does not count toward the room's media budget. With `storeMedia`
set, a picture inserted from a `data:` URL is shared as a media token too, instead of as its
base64 text on the slide. A `data:` URL the room already holds as text stays as it is.

A participant draws the file once its `loadMedia` returns the bytes; until then the slide keeps
the token and draws nothing. A few files are read at a time, so `loadMedia` should always settle.
When a read fails, or a participant has no `loadMedia`, the slide carries a
`COLLABORATION_MEDIA_UNREADABLE` warning and the viewer says that the file could not be read.
Configure a new `loadMedia` function to try those files again. A participant with an older version
reports the file as withheld (`COLLABORATION_MEDIA_WITHHELD`). Give every participant the same
`loadMedia`.

::: warning Check what a reference belongs to
"This user may read the file" is not enough. A participant can write the reference of another
user's private file into the room, and the viewer of a user who may read it would show it there.
The viewer never puts bytes it got from `loadMedia` back into the room or into `storeMedia`, but
only your check keeps files of other decks out of this one.
:::

If `storeMedia` rejects or returns nothing, the bytes go in the room as before. While it runs, the
slide already holds the file's token: if the page closes before `storeMedia` finishes, no
participant can show that file. Wait for running uploads before you close the viewer.

For integrations that prepare edits before writing them, use `storage: 'host-only'`
with `storeMedia` and `loadMedia`. Before calling `writeSlidesToYDoc` or `reconcileSlidesInYDoc`,
await `prepareSlidesForHostMedia(candidateSlides, doc, signal)`. It uploads new media but writes
nothing to the shared document. Check that the edit is still current after the await. Write the
same candidate in the usual synchronous write path; the new media references and slides are then
committed together. Unprepared writes are rejected without replacing the old slides. There is no
inline fallback on upload failure. `storeMedia` must resolve only after the reference is durable
and readable by other authorized participants.

Keep failed or cancelled edits out of the room. Retry by preparing the edit again, not by writing a
stale candidate over edits that arrived in the meantime. An abort stops publication, not an upload
already running in host storage. Existing inline room media remains readable and is not migrated.

For a built-in viewer with a borrowed session, set `hostMedia` on the viewer's `collaboration`
configuration instead of preparing each command yourself:

```ts
const collaboration = {
	...roomConfig,
	externalSession,
	hostMedia: { storeMedia, loadMedia, onWriteError: showSaveError },
};
```

The viewer stages new media for insertion, paste and replacement. If storage rejects, the room
retains its last accepted slides and `onWriteError` receives the error. The edit stays on screen, and
the next local edit tries again. When the room changes meanwhile, the edit is merged into the changed
slides and published with the upload already made, or tried again a few seconds after a failure.
Closing the session or losing readiness cancels pending publication. Detaching releases the viewer's
callbacks without clearing any separate media policy installed by the host in the core.

Use `packageBackedMedia` and `hostMedia` together to keep original media in the attached PPTX
and store newly added or replaced media through the host. The viewer does not upload existing
package media again. Keep the matching backing PPTX attached for Save.

`hostMedia.preferDataUrls` can still be used with a data-URL content policy. Display URLs for
media tokens in rich text and nested slide data (such as table cells and group contents) are
room-local, even when the bytes match inline media or another token. Keep those URLs unchanged
when editing or copying within the same room. Splitting a run or reordering nested content keeps
its media source. Use the export snapshot for standalone embedded data.

PowerPoint Save serializes a hydrated snapshot of the shared slides, and refuses while a local
media edit is pending or has failed, or while a referenced file cannot be read. Reuse Slides and
slide-package paste also require a media-ready destination. They keep the destination's existing
media references and stage only media from the imported slides. If a read is pending or an upload
fails, the command rejects without changing the open deck or the room. Retry after the read
completes or storage is available. Every participant needs a `loadMedia` implementation that
checks both room ownership of the reference and the participant's authority to read it.

A room shares slides, not the table styles and embedded fonts of a deck. Slides that bring some of
those keep them in the copy of whoever inserted them, and the viewer says so in a notice.

After pending local edits are committed, use `readSlidesForExport(doc)` for a host export of the
current room. Shared media is given to the PPTX writer as embedded data regardless of the display
URL setting. The export reports unresolved media rather than saving blank pictures. If a host read
is still pending, retry after the media observer reports its arrival.

## Trying the demos

Start the demo relay (`bun run collab`) and a framework demo, then open:

```text
/?externalSession=1&room=example&sample=1&server=ws://localhost:1234
```

A second participant uses the same room without `sample=1`. The host strip exposes
readiness and editor mount controls while retaining the document and provider. The
demo disables BroadcastChannel so synchronization uses the WebSocket relay.

Add `&headless=1` to try custom chrome in any of the five demos. These examples use
the binding's public building blocks without mounting a hidden full viewer. Their
host-owned Save button calls the public serialization path; the zoom selector lets
you check remote cursors and selection outlines at different scales.

See [React hooks](/react/hooks), [Vue collaboration](/vue/collaboration),
[Angular collaboration](/angular/collaboration), [Svelte collaboration](/svelte/collaboration)
and [Vanilla custom shells](/vanilla/api#custom-shell-collaboration) for each composition.

For a complete application around this option (accounts, permission-checked relay, live access
changes, owner versions and a gated AI route), see
[Review inside your application](/guide/review-workflow).
