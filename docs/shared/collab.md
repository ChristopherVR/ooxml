# The `collab` area (`ooxml-core/collab`)

Format-neutral real-time collaboration on Yjs. It owns the logic that has nothing to do with a particular document format or UI: session and provider lifecycle, awareness and presence, a transport-neutral sync protocol, update codecs, ordering helpers, binary asset sync and the seam products plug their document model into. `yjs`, `y-protocols` and `lib0` are real dependencies of the package (not optional peers); a host that also installs `yjs` itself must dedupe it, because two Yjs copies break `instanceof` checks.

## What moved here, what stayed

The format-neutral parts were generalised from the PowerPoint Yjs collaboration modules and the Word `prosemirror-collab` presence code, which were in the separate viewer repositories at the time. Per-module provenance is in `PROVENANCE.md`.

Moved (generalised, DOM-free):

- Validation and sanitising of anything a peer sends: room id, names (linear-time HTML strip), colours, avatar URLs, indices, coordinates, mixed-content detection.
- Identity: roles, palette, deterministic colours, labels, initials, roster, per-client collision-resistant id generator.
- Presence model, `presence` awareness field, derivation of the remote list (stale and malformed entries dropped), throttled publisher, borrowed-awareness lease for host-owned sessions.
- Lifecycle: `pagehide`/`beforeunload`/bfcache teardown and the synchronous same-browser departure channel (the viewers' ghost-collaborator fixes).
- Policies: first-write sync gate, "does the room replace a loaded document", broadcast auto-follow.
- Asset sync (binary payloads in a separate Y.Map, version counter for in-place swaps), parametrised by an `AssetSpec`.
- Docx-side ordering rules without ProseMirror: version classification, idempotent retries, sequence tracking, bounded caches.
- New: update codec with defensive application, typed emitter, `Transport` and `SyncProvider` interfaces, the y-websocket-compatible transport provider, in-memory and WebSocket transports, y-websocket/y-webrtc adapter, session object, `DocumentAdapter`/`bindDocument`.

Not format-neutral, so they live with their product (all in this repository):

- PowerPoint: the slide/element to Y.Map schema and its DOM-free sync (`collaboration-sync.ts`, `-reconcile`, `-live-patch*`, the `-text-*` codec, merge and session modules, `-assets`, `-departure`, `-load-origin`) are in `src/core/pptx/editor/render/`, with the field schema in `src/core/pptx/core/types/collaboration-field-schema.ts`. The editor-side modules (the inline editor and its DOM, `-shell-state`, `-presence-projector`, `-writeback`, `collaboration-options.ts` and `collaboration-owned-session.ts`) are in `src/ui/src/pptx/render/`.
- Word: the `prosemirror-collab` client and authority (`CollaborationClient`, `CollaborationAuthority`, step batches), the identity and protocol modules and the Yjs variant (`yjs-collaboration.ts`) are in `src/core/docx/ui/collaboration*.ts`. They depend on ProseMirror steps. Word is on an authority/step protocol, PowerPoint on a CRDT; this area does not unify the two engines, it shares everything around them (see "Who uses what").
- Excel and Visio map their models to Yjs in their own areas (`ooxml-core/xlsx/collab`, `ooxml-core/visio/collab`, below).

## API

```ts
import {
	createCollabSession,
	transportProvider,
	createMemoryHub,
	createWebSocketTransport,
	roomUrl,
	bindDocument,
	LOCAL_ORIGIN,
	type DocumentAdapter,
} from 'ooxml-core/collab';
```

**Session**

- `createCollabSession<P>({ roomId, provider, user: { name, color?, avatar?, role? }, doc?, initialPresence?, sanitizePayload?, onReady?, teardown?, heartbeatMs?, syncGraceMs?, connectionTimeoutMs?, autoConnect? })` returns a `CollabSession<P>`: `doc`, `awareness`, `clientId`, `status`, `synced`, `canWrite()`, `peers()`, `updatePresence(patch)`, `connect()`, `disconnect()`, `destroy()` and typed `on('status' | 'synced' | 'peers' | 'ready' | 'error', ...)`.
- `P` is the product's "where am I" payload (Word: selection anchor/head; PowerPoint: slide index, cursor, selected shape). `sanitizePayload(raw)` validates what peers send and returns `null` to hide a peer.
- `canWrite()` is true once the gate opened (provider synced, or the grace period passed for a lone peer on a mesh transport) and the role is not `viewer`. A user `disconnect()` resets the gate; a transient provider drop does not, so ordinary offline Yjs edits keep working and merge on reconnect.
- `reconnect()` explicitly disconnects and reconnects while retaining the same document and offline updates. `resync()` returns false if disconnected or the provider lacks this optional capability. The stock transport provider requests remote differences and sends a local snapshot to repair missing updates in both directions without leaving the room. This can send more bytes than an ordinary incremental update. Sync completion is not a durable-save acknowledgement.
- Attaching a provider that is already synced immediately opens the session gate. A read-only document binding also adopts an already-synced room; its role continues to prohibit publication.

**Providers and transports**

- `SyncProvider` (`connect`, `disconnect`, `destroy`, `status`, `synced`, `on('status' | 'synced' | 'error')`) is what a session talks to; `ProviderFactory = ({ doc, awareness, roomId }) => SyncProvider`.
- `Transport` is a byte channel: `connect(handlers)`, `send(bytes)`, `disconnect()`; handlers `open`, `close`, `message`, `error` and optional `peer` (mesh: a peer joined). Reconnect policy belongs to the transport.
- `transportProvider({ transport })` is the stock provider. It speaks the y-websocket wire format (sync step 1/2/update, awareness, query-awareness), so the WebSocket transport works against a stock y-websocket server. Inbound messages are decoded defensively: malformed, truncated, unknown or oversized messages become `error` events and are dropped; updates are structurally validated before they touch the document.
- `createWebSocketTransport({ url, WebSocket?, baseDelayMs?, maxDelayMs?, maxRetries?, protocols?, pageProtocol? })` with exponential backoff and a mixed-content fail-fast. `url` may instead be an async function returning `{ url, protocols }`, called before every attempt, so a short-lived credential is fetched fresh for each reconnect. `createMemoryHub({ async?, filter? }).createTransport(room)` is the in-memory mesh used by tests and local-first prototypes. `createBroadcastTransport({ roomId, prefix?, BroadcastChannel? })` is the same-browser mesh over `BroadcastChannel`: tabs and windows of one origin share a room with no server and nothing leaving the device (`canBroadcast()` tells whether it is available).
- WebRTC: write a `Transport` over your data channel, or wrap an existing y-webrtc/y-websocket provider with `adaptYjsProvider(provider)`. `observeExternalSession` and `borrowAwareness` cover host-owned sessions the viewer must not destroy.

**Pure helpers**: `codec` (`encodeSnapshot`, `encodeDiff`, `applyUpdateSafe`, `validateUpdate`, `restoreSnapshot`, `mergeUpdates`, base64), `ordering` (`classifyVersion`, `IdempotencyCache`, `SequenceTracker`, `BoundedMap`, `freezeDeep`), `presence`/`identity`/`validation`, `policy`, `lifecycle`, `assets` (`createAssetSync(spec)`).

**Product seam**: `DocumentAdapter<TModel>` (`isEmpty`, `read`, `write(doc, model, LOCAL_ORIGIN)`, `observe`) and `bindDocument(session, adapter, { getLocalModel, onRemoteModel })`, which seeds an empty room once writes are allowed, adopts a non-empty one, skips echoes of its own writes and gates `push(model)` / `handleLoad(origin, model)` (bootstrap loads lose to the room, user loads are published).

`packageAdapter({ name?, maxBytes? })` is a ready-made `DocumentAdapter<{ bytes, revision }>` that shares the whole saved package (VSDX, DOCX, PPTX, XLSX). It is the fallback for products whose edits produce a new package and have no mergeable mapping (Excel and Visio have their own adapters, below). It never merges: the last package written wins, and packages above `maxBytes` (32 MiB by default) are refused.

## Immutable base and edit-only room (`openBaseOverlay`)

For a host that already distributes an immutable base, keep the full document local and send
only subsequent changes. Supply the **same Yjs V1 seed bytes** to every participant. Two
independently imported documents with identical visible text but different item IDs are not
interchangeable. Pin the base and codec version for the lifetime of the room.

```ts
import { openBaseOverlay } from 'ooxml-core/collab';

const overlay = openBaseOverlay({
	room, // dedicated provider Y.Doc, synchronized before join
	baseId,
	base, // immutable package ID and full Yjs update, supplied out of band
	initialize: provisioning, // true once, exclusively, before admitting other peers
	onError: stopEditingAndOfferRecovery,
});
// Use overlay.doc with the editor. Persist room, not overlay.doc.
// After the last save and when no editor uses the document:
overlay.destroy(); // the host still owns the provider and room
```

The room holds a base fingerprint and an append-only array of binary updates. The nested
updates may reference base items that a storage server never received. Do not feed those
updates directly to an empty server document. Do not mix overlay rooms and ordinary rooms.
The server can merge the envelope but cannot inspect the editor state without the base.

Opening fails synchronously on a missing or mismatched base or invalid history. A live
failure detaches both directions, sets `overlay.error` and calls `onError`. Do not mark the
local edit saved; the local document remains available until `destroy()`. `maxBytes` bounds
the cumulative edit payload (default 32 MiB), not envelope overhead, the base, or provider
messages. The local base must independently fit the 32 MiB `MAX_UPDATE_BYTES` limit.
Enforce transport and storage budgets separately. An overlay saves initial sync
bytes, not local memory. Each edit adds history, including subsequently deleted content.
Retain the base for recovery and coordinate a new base and room before the budget is reached.
Never truncate a live history, or replace its base with a later export.

## Update limits (`scanUpdate`)

Yjs allocates one object per struct, per delete range and per object, array or byte array inside a JSON or `any` content while it decodes an update. A struct can be two bytes long, so a byte limit alone let a 32 MiB frame allocate about 16.8 million objects, enough to exhaust a 1 GiB heap. `scanUpdate(update, limits)` walks the v1 encoding with a cursor, allocates nothing in proportion to the update, and refuses one over budget before any of it is decoded. Primitive values are not counted: each takes at least a byte of the update and allocates little more. `validateUpdate` and `applyUpdateSafe` run it first, so `transportProvider` (WebSocket, BroadcastChannel and memory transports) and the Teams server check every inbound update; `guardProviderUpdates(provider)` does the same for a y-websocket `WebsocketProvider`, which applies sync messages itself (PowerPoint's websocket transport and `adaptYjsProvider` call it).

The budget is proportional to the update: `defaultUpdateLimits(bytes)` allows one struct per `MIN_BYTES_PER_STRUCT` (4) bytes and one deleted range per `MIN_BYTES_PER_DELETE_RANGE` (2) bytes. Measured on 2026-11-19, first syncs (the whole document in one update) of legitimate documents, counted as `scanUpdate` counts:

| Document                                              | Update size | Structs   | Bytes per struct |
| ----------------------------------------------------- | ----------- | --------- | ---------------- |
| Excel, 500,000 boolean cells (the densest measured)   | 12.9 MB     | 1,500,032 | 8.6              |
| Excel, 500,000 numeric cells                          | 14.4 MB     | 1,500,032 | 9.6              |
| Excel, 1,200,000 mixed cells (text, styled, formulas) | 44.0 MB     | 3,600,039 | 12.2             |
| Excel, 500,000 styled cells                           | 21.3 MB     | 1,500,053 | 14.2             |
| Word, 20,000 paragraphs, every word formatted         | 14.7 MB     | 840,001   | 17.5             |
| Teams, one channel with 20,000 messages               | 4.0 MB      | 220,014   | 18.3             |
| Text after 50,000 random inserts and deletes          | 0.6 MB      | 34,841    | 17.7             |
| Text with every other character deleted               | 2.5 MB      | 200,001   | 12.4             |
| Densest PowerPoint fixture deck                       | 2 KB        | 68        | 30.5             |
| Densest Visio fixture drawing                         | 0.9 MB      | 20,555    | 44.8             |

Excel spends three structs per cell (the map entry, its `any` content and the cell object), so every first sync a real document produces uses less than half its budget, at any size. Deleted ranges get the smallest budget every well-formed delete set meets, because an update that only deletes characters early in a document legitimately spends 2 to 3 bytes per range, and a range costs a few times less to decode than a struct (32 MiB of ranges peaks under 1 GB of memory, as a dense workbook of that size does). A frame of two-byte structs holds twice its budget and is refused after a scan of a few milliseconds. A frame exactly at the budget costs about as much memory to decode as a legitimate update of the same size: in Node 24, checking and applying a 16 MiB first sync of a dense workbook, or a 16 MiB frame at the budget, peaks near 0.6 GB, and 30 MiB of either near 1.1 GB to 1.7 GB. The frame size, not the struct count, is therefore what bounds a server's memory, and the Teams server's default largest sync message is 32 MiB or a 64th of its heap, whichever is smaller (8 MiB for a 512 MiB heap, which was measured to survive 8 MiB frames at the budget and to fail on some 16 MiB ones). Browser clients keep `MAX_UPDATE_BYTES` (32 MiB) so the first sync of a large workbook or a document with many pictures still opens. Pass `maxStructs` and `maxDeleteRanges` (in `ApplyOptions`, `validateUpdate`'s `limits` or `guardProviderUpdates`'s options) to set absolute limits instead; the Teams server takes `maxUpdateStructs` and `maxSyncBytes`.

A y-webrtc provider applies peer messages inside y-webrtc with no hook, so it is not scanned; what one WebRTC data channel message can allocate is bounded only by the browser's maximum message size (256 KiB in Chromium, larger in Firefox). A provider a host supplies itself is the host's to guard; `guardProviderUpdates` covers y-websocket ones.

## Awareness limits (`scanAwarenessUpdate`)

Presence is bounded separately from document updates, because a refused presence message must not end the session. `scanAwarenessUpdate(update, known, limits)` reads an awareness update without parsing any state and refuses one that lists more than `maxAwarenessEntries` clients (default 1024), carries a state over `maxAwarenessStateChars` characters (65536, the reference server's per-client limit) or would make this copy track more than `maxAwarenessPeers` clients (4096). The peer budget counts the awareness clock table (`awareness.meta`), which y-protocols fills for every id it sees, null states included, and never shrinks; `scanAwarenessFor(awareness, update, limits)` first drops remote entries with no state that are older than 30 seconds when the table is half full, so honest churn does not exhaust it. `transportProvider` and `guardProviderUpdates` run it on every inbound awareness message and drop one over budget (reported as an `error` event; `adaptYjsProvider` emits it too, and `guardProviderUpdates` calls `onAwarenessRejected`). The Teams server silently drops an awareness message listing more than 256 clients (`maxEntries` of `filterAwareness`) without closing the socket, because y-websocket clients echo every id of a room; an oversized state still closes it as `1009 presence too large`, and a connection speaks for at most a few client ids. y-webrtc is not covered, as above.

## Refusals (`UpdateRefusedError`)

A refused update would leave the copy without it, and without every later change built on it, so a refusal stops the sync instead of letting the copy drift silently. `transportProvider` and `adaptYjsProvider` disconnect, report status `error` and emit an `UpdateRefusedError` (reason first, so a listener that hears the status change already knows why). The session records the code as `refusal` until it connects again, `collaborationStateOf` reports it, and the document is never changed by the refused update. The WebSocket transport turns the server's refusals into the same error: a close with code 1009 (a change too large or too complex, or a full document) stops at once, and a repeated 1008 `update rejected` stops after `maxRejectedRetries`.

| Code              | When                                                      |
| ----------------- | --------------------------------------------------------- |
| `too-large`       | An update from the room is over its byte or struct budget |
| `malformed`       | An update from the room is not a well-formed Yjs update   |
| `server-rejected` | The server refused a change this client sent              |
| `server-full`     | The shared document is at the server's size limit         |

`message` is the English sentence to show and the key of `collabStrings` (`ooxml-core/i18n`), which holds every locale; `translateCollabText(text, locale)` from the same subpath translates it. `isUpdateRefusal(error)` also recognises an error from another copy of the package. Each product shows the sentence in its display language: Excel and PowerPoint as a toast, Word and Visio through `document-error` (Visio also on File > Share), Teams as a notice. `LEFT_OUT_MESSAGE` is the sentence for values a collaborator sent that were left out because their field does not allow them (`onLeftOut` of `bindWorkbookSession`, PowerPoint's remote-value warnings).

## Write-back scheduler (`createWriteBackScheduler`)

One DOM-free scheduler for the elected writer (a room's owner), shared by the PowerPoint and Visio editors (`write-back.ts`, `write-back-lifecycle.ts`):

```ts
const writer = createWriteBackScheduler({
	serialize: () => exportBytes(), // Uint8Array | null | Promise of either; null means nothing to save yet
	write: (bytes) => upload(bytes), // void, or a Promise that is the acknowledgement
	debounceMs: 5000, // trailing debounce
	retry: { attempts: 4, baseDelayMs: 1000, maxDelayMs: 30000 }, // optional; attempts include the first try
	onStatus: (state) => {}, // idle | pending | saving | saved | failed, lastSavedAt, lastError
});
writer.schedule(); // on every change
await writer.flush(); // write now, resolves when acknowledged, rejects when it failed after its retries
writer.cancel(); // drop pending work; dispose() stops for good
```

At most one write is in flight; changes made during a write coalesce into one follow-up write after the next quiet period. A returned promise is the acknowledgement; a plain `void` return counts as acknowledged at once. A rejection (or a throwing `serialize`) is retried with exponential backoff up to `retry.attempts` tries, then the status is `failed` with `lastError` and the change stays unsaved: the next `schedule()` or `flush()` tries again. `flush()` skips a retry backoff. `timers` and `now` are injectable for tests. `writeBackStateOf(state)` gives the JSON-friendly `CollaborationWriteBackState` that editors report as the optional `writeBack` field of `CollaborationState` (owners only).

`flushWriteBackOnPageClose(scheduler, { window?, document?, onError? })` is the hook point for page close: it flushes unsaved work on `pagehide` and when `visibilitychange` turns hidden, and returns the function that removes the listeners. The targets are structural (default: the globals), so core stays DOM-free; the PowerPoint shared layer and the Visio viewer register it. Browsers do not wait for asynchronous work when a page unloads, so a write that needs a network round trip can still be lost on close. A host whose `write` must survive a close should send the bytes with `navigator.sendBeacon(url, bytes)` or `fetch(url, { method: 'PUT', body: bytes, keepalive: true })`, which the browser completes after the page is gone (keepalive bodies are capped at about 64 KiB, so a large document may still not make it).

## Embedding contract (every editor)

A host embedding more than one product integrates collaboration once (issue #152). Every editor element takes the same `collaboration` property and reports the same state; the types and helpers are in `embedding.ts`:

- `CollaborationOptions<P>`: `roomId`, `serverUrl` (y-websocket compatible), `authToken` (the server's `token` query parameter, or the WebRTC room password), `provider` (a `ProviderFactory`), `webrtc` (`{ WebrtcProvider, signaling?, password? }`: the host passes the class from its own `y-webrtc` install, wrapped by `webrtcProvider`, so the package takes no WebRTC dependency), `session` (a host-owned `CollabSession`, never destroyed by the editor), `user` (`name`, `color`, `avatar`, `role`) and `intent` (`join` never seeds an empty room). One transport is used, in this order: `session`, `provider`, `webrtc`, `serverUrl`, else a BroadcastChannel between windows of this browser.
- `CollaborativeEditor`: the element surface. `collaboration` is declarative (while set the open document is shared, `null` leaves), `collaborationState` returns a `CollaborationState` (`active`, `roomId`, `status`, `synced`, `people`, and this window's `role` when it has one), `stopCollaboration()` and `reconnectCollaboration()`. Elements dispatch `collaboration-change` (`COLLABORATION_CHANGE_EVENT`) with the state as detail; every framework binding takes a `collaboration` prop and relays the event in its usual style (Word and Excel: `onCollaborationChange`, `@collaboration-change`, `(collaborationChange)`, `oncollaborationchange`; Visio: its `events` map and Angular `(collaborationChange)`). PowerPoint accepts the same options (`session`, `provider`, `user`, `intent`, `roomId`, `serverUrl`) in its `collaboration` prop through `resolveCollaborationConfig`, and reports the same `CollaborationState` from every binding (React `onCollaborationChange`, Vue `collaboration-change`, Angular `(collaborationChange)`, Svelte `oncollaborationchange`, Vanilla `onCollaborationChange` and `getCollaborationState()`). Without a `session`, a `provider`, or shared-contract input naming no `serverUrl` or `transport` (a BroadcastChannel room, prefix `ooxml-pptx:`), is opened by the viewer through `openCollaborationSession` (`openOwnedCollaboration` in `ooxml-ui/pptx`) and destroyed when collaboration stops; a legacy config with `serverUrl` or `transport: 'webrtc'` keeps y-websocket and y-webrtc.
- `openCollaborationSession(options, defaults)` is what an editor calls: it returns the host's session (`owned: false`) or opens one it owns, with the product's broadcast prefix, presence sanitiser and default user name. `collaborationStateOf(session)` and `onCollaborationStateChange(session, listener)` derive the reported state.
- `toExternalSession(session)` presents a `CollabSession` as the borrowed `ExternalSession` (doc, awareness, stable `getSnapshot`, `subscribe`) that viewers taking host-owned Yjs resources observe; `synced` is the session's write gate.

The off state, the change event, the room-name messages, `collaborationStateOf` and `onCollaborationStateChange` live in `embedding-state.ts`, which reads a session without creating one, so they load without Yjs (next section).

The document engine behind the contract still differs per product (Excel merges cell by cell, Word maps its document to Yjs, Visio shares a drawing property by property and keeps only masters, styles, theme and similar parts last-write-wins, PowerPoint keeps its slide schema), so what merges concurrently differs too; each product's docs state its limits. A host session must be created with the product's presence sanitiser (for example `sanitizeXlsxPresence`), so one session cannot be passed to two different products.

## Loading collaboration only when a document is shared (`ooxml-core/collab/light`)

Yjs, y-protocols, the sessions, transports and codecs are most of what collaboration costs to download, and a document nobody shares needs none of them. `ooxml-core/collab/light` is the part of this area that loads no Yjs: the off state and state helpers above, validation and sanitising, identity, presence, ordering, policies, refusals (`UpdateRefusedError`, `isUpdateRefusal`), the Share dialog's helpers (`share.ts`), teardown (`registerTeardown`) and write-back scheduling, with the contract's types. Every value it exports is also exported by `ooxml-core/collab`, and the two entries share one copy of each module, so an `UpdateRefusedError` from one is an instance of the other's class. `collab/light/index.test.ts` checks that it imports no package.

Product code that runs for every document (an editor's chrome, its Share button, its state reporting) imports `ooxml-core/collab/light`; code that runs once a document is shared imports `ooxml-core/collab`, loaded with `import()` when sharing starts (Excel's `collaboration.ts`, Visio's `viewer-share.ts`, PowerPoint's `openOwnedCollaboration` and its y-websocket update guard). Keep the two apart: a bundler that sees `ooxml-core/collab` imported statically anywhere in a screen's graph cannot split the `import()` of it off, and the whole runtime then loads with the screen. The Share dialog (`office-ui-share-dialog`) still loads with each editor: `ooxml-ui/controls` defines it with every other shared control, and loading it on demand would split it from that bundle's shared chunk, which costs `ooxml-ui/controls` more than its budget allows.

Word's editor reaches its collaboration code (the `prosemirror-collab` client, the Yjs binding and its cursors, y-prosemirror and the room sessions) only through `src/ui/src/docx/collaboration-loader.ts`:

- `ooxml-ui/docx` provides the stack when it loads, so `startCollaboration` and `startYjsCollaboration` are synchronous, as they have always been, and nothing changes for a host that imports it.
- `ooxml-ui/docx/editor` is the same `<docx-editor>` without the stack. The `collaboration` property loads it before joining (the first `collaboration-change` then comes once it has loaded); a host that calls `startCollaboration` or `startYjsCollaboration` awaits `prepareDocxCollaboration()` first (it resolves at once when the stack is already loaded); without it they throw an error that says so. The suite loads Word this way.
- The editor reads `wordYjsPluginKey`, `wordYjsUndo`, `wordYjsRedo` and `isWordYjsRemoteTransaction` on every document; they live in `src/core/docx/ui/yjs-commands.ts`, which loads no Yjs, and `ooxml-core/docx/ui` still exports them.

`scripts/perf/blank-document-engines.test.mjs` fails when a blank Word, Excel, PowerPoint or Visio document loads the collaboration runtime (or, for Word, its collaboration bindings) before a dynamic import, and the suite request check (`scripts/suite/suite-requests-check.mjs`) fails when New in an app downloads what that test forbids. Teams needs collaboration for every workspace and loads `ooxml-core/collab` up front by design.

## Honest limits

- Validation checks structure and size, not semantics: a well-formed update from an authorised peer can still carry content the product must validate when it reads the model back. PowerPoint checks element ids, resource URLs and MIME types as it reads slides from the room (`collaboration-remote-values.ts`).
- There is no authentication, authorisation or persistence here; `role: 'viewer'` is advisory on the client. A server must enforce permissions. `demos/pptx/demo-host-review` shows one way (signed room tickets, `openteams-server`'s `authorizeSync` hook dropping writes from read-only sockets, live access changes); its recipe is the PowerPoint guide "Review inside your application" (`docs/pptx/guide/review-workflow.md`).
- Awareness has no integrity protection; presence is sanitised for display, not trusted.
- Asset entries are not garbage-collected when their owner is deleted.
- PowerPoint's media map (`pptx:media`, below) holds at most 16 MiB per room (128 KiB over y-webrtc), so the first sync stays inside the transport's limit; it is not a transport for large video.
- No Word layout, document or PowerPoint model parity is claimed: this area only moves bytes and presence.

## PowerPoint pictures and media in a room

A loaded deck shows its pictures, fills and video from `blob:` URLs, which only the page that made them can resolve. The PowerPoint writers never put one in the room: each is written as a media token, `ooxml-media:<id>` (`collaboration-media-token.ts`), and after the write the participant whose page holds the URL puts its bytes in the `pptx:media` map as `{ t: <MIME type>, b: <bytes> }` under that id (`collaboration-media.ts`). An embedded audio or video element names only its part, so the binding passes the URLs it plays media from (`configureCollaborationMedia(doc, { localMediaUrl })`, called by every binding when it attaches to a room). Readers turn each token into a URL of their own page (a `blob:` URL for a raster picture, audio or video, a `data:` URL otherwise, so an SVG never runs in the application's origin), checked against the type of the field it lands in; a token whose bytes have not arrived stays in the slide as it is (it draws nothing, and writing the slide back keeps it in the room) until they do (`observeYDocSlides` also observes the media map), and a raw `blob:` URL a peer wrote is refused.

The room's media stay under `MAX_SHARED_MEDIA_BYTES` (16 MiB, half of `MAX_UPDATE_BYTES`; `MAX_PEER_TO_PEER_MEDIA_BYTES`, 128 KiB, in a y-webrtc room, which sends a joiner the whole room in one data channel message and Chromium refuses one over 256 KiB): a file that would go over it is written as `{ t, n }` without its bytes, and readers keep its token and report `COLLABORATION_MEDIA_WITHHELD` on its slide. Entries no slide or asset refers to any more are removed before new bytes are added. Linked pictures and media (`http(s)` URLs) are never fetched and re-sent: they stay links in the room, and each viewer gates them where it draws (Enable Content, see `docs/shared/external-content.md`).

A host with its own file storage can keep new media out of the room (`configureCollaborationMedia(doc, { storeMedia, loadMedia, preferDataUrls? })`). The participant that shares a file passes its bytes to `storeMedia` and writes `{ t, r: <reference>, n }` (a reference of at most `MAX_MEDIA_REFERENCE_LENGTH`, 2048 characters, which costs nothing against the budget); if `storeMedia` rejects or returns nothing, the bytes go in the room as before. With `storeMedia` set, base64 `data:` URLs new to the room are written as tokens too (`collectSharedMedia(write, shareDataUrl)`), and their bytes are decoded in place rather than requested; one the room already holds as text, which readers note as they read it, stays text, so publishing unchanged slides writes nothing. A reader that meets a reference calls its `loadMedia` once, keeps the token while it waits (and after a failure, which is not retried), then mints a URL (a `data:` URL with `preferDataUrls`, for pages whose content security policy blocks reading `blob:` URLs back) and calls every `observeYDocSlides` handler with the origin `HOST_MEDIA_LOADED_ORIGIN`. A `data:` URL a reader minted is written back as its token in any room, never as its text. Older readers see a reference entry as withheld bytes.

## Who uses what

The viewers are workspace members of this repository and import `ooxml-core/collab` directly; there is no separate adoption step.

| Product    | Document engine                                                              | Where                                             |
| ---------- | ---------------------------------------------------------------------------- | ------------------------------------------------- |
| PowerPoint | Yjs slide schema, `createAssetSync`, shared presence and lifecycle helpers   | `src/core/pptx/editor/render/`, `src/ui/src/pptx` |
| Word       | `prosemirror-collab` steps, shared identity, ordering and validation helpers | `src/core/docx/ui/collaboration*.ts`              |
| Excel      | `ooxml-core/xlsx/collab` (field by field)                                    | `src/core/xlsx/collab/`, `src/ui/src/xlsx`        |
| Visio      | `ooxml-core/visio/collab` (property by property)                             | `src/core/visio/collab/`, `src/ui/src/visio`      |

The viewers keep only UI: cursor and selection rendering, the Share dialog, status chips and remote-selection decorations.

## xlsx adapter (`ooxml-core/xlsx/collab`)

The first product mapping that lives in its format area. It maps the spreadsheet model to Yjs field by field, so concurrent edits merge instead of replacing the whole package.

**Schema.** Five top-level maps (top-level types never conflict when two peers initialise a room at once; nested maps created concurrently would lose one side):

- `xlsx:meta`: schema version, the room's default format key, `date1904`.
- `xlsx:styles`: format key to resolved `CellStyle`. Style ids are indexes into one workbook's `styles` array, so two peers adding a format at once would both claim the next index. The shared table is content-addressed instead: the key is a 53-bit hash of the format's canonical JSON (`styleKey`), entries are immutable, and each peer interns what it reads into its own array. One copy per distinct format keeps it small; a cell carries only the key, and no key when it has the room's default format.
- `xlsx:names`: `sheetKey!name` (lower case; empty sheet key for workbook scope) to `{ n, f, k?, h?, c? }`.
- `xlsx:book`: workbook settings, `props` (document properties) and `lock` (structure protection, below).
- `xlsx:sheets`: sheet key to a `Y.Map` with `props` (name, sheetId, fractional `order`, state, tab colour, default row height and column width, and the sheet settings below), `cells` (`A1` to `{ v, t, f?, s?, a?, r?, d?, l? }`: value, type `n`/`s`/`b`/`e`, formula, format key, array range, rich text, dynamic-array and legacy-formula flags), `rows` (1-based row number to size/custom/hidden/format/outline), `cols` (`C:E` span to the same) and `merges` (`A1:B2` to `true`).

A sheet key is minted by the peer that adds the sheet (`<clientId>-<n>`), never the name or index, so renames and moves keep it and concurrent adds never collide. Cell entries are plain JSON, so a cell is replaced atomically: concurrent edits to different cells both survive, edits to the same cell resolve to one value by Yjs ordering on every peer. An empty entry keeps an explicitly formatted blank cell that uses the room's default style. Spill results are not shared (every peer recomputes them); formula cells carry their cached value when they are written, and every peer recalculates after applying a change.

**Deterministic conflict rules.** Names and sheetIds that collide after concurrent adds are made unique on read, in key order (`Sheet2`, `Sheet2 (2)`). Concurrent moves of different sheets both apply (orders are per sheet; a local move rewrites the fewest orders). Concurrent splits of one column span resolve, column by column, to the narrowest span (the most specific edit). Overlapping concurrent merges keep the first in row-major order. A deleted sheet wins over concurrent edits on it.

**API.**

- `bindWorkbookSession(session, editSession, { onError? })` is the one call a UI needs. Each local edit-session change becomes one transaction tagged `XLSX_EDIT_ORIGIN` that writes only what differs (the changed ranges for cell and format edits, the whole workbook for structural ones). Remote transactions are applied to the session through `editSession.applyExternal`, which recalculates and announces them to `onChange` listeners with `external: true` but never records them in the session's history. `undo()`/`redo()` run a `Y.UndoManager` that tracks only `XLSX_EDIT_ORIGIN`, one step per edit, so they never revert a collaborator's work; route Ctrl+Z through the binding while bound. It follows `bindDocument`'s lifecycle: seed an empty room once writes are allowed (origin `XLSX_SYNC_ORIGIN`, not undoable), adopt a non-empty one, and publish edits made while writes were blocked once they are allowed again. `setSelection(sheet, range)` and `remoteSelections()` carry presence as `{ sheet: <sheet key>, range: 'B2:C4' }`; pass `sanitizeXlsxPresence` as the session's `sanitizePayload`.
- `xlsxDocumentAdapter({ base? })` is a whole-model `DocumentAdapter<Workbook>` for `bindDocument`; `write` reconciles the full workbook (differences only), `read` materialises it onto a clone of `base` (so unshared parts survive) or a new workbook. `readSharedWorkbook` and `writeSharedWorkbook` are the same operations without the adapter.

**Object lists.** Eight more top-level maps, `xlsx:comments`, `xlsx:replies`, `xlsx:cf`, `xlsx:dv`, `xlsx:links`, `xlsx:tables`, `xlsx:charts` and `xlsx:ink`, hold entries keyed `<sheetKey>/<item key>`; being top-level, no peer ever creates them, so peers writing first at once (or on a room written before they existed) lose nothing. `meta.parts = 1` stamps rooms whose writers share them; a joiner leaves its own lists alone until the stamp is set. The item key is the cell address for a note, the range for a link and a minted key for the rest (replies: one entry per reply, tagged with its note); see `xlsx/collab/part-specs.ts` and `keyed.ts`. Entries are `{ i, d }` (position, plain JSON, validated on read), so concurrent edits to different items both survive and edits to one item are last-writer-wins per item (per chart for charts: the whole `ChartObject` with its neutral `chartSpace`, unmodelled content included; per drawing for ink: the whole `InkObject` with its anchor and strokes, while the anchor XML as read and its fallback picture stay with the peer that read them, and ink read only in part is not shared). Ink is read only once `meta.ink = 1` is set, which builds that share it write, so a room written by an older build that kept ink local leaves each peer's own ink alone. Item identity is tracked per binding; a restored copy is matched by content, then by name. Part names are never shared: a peer keeps its own, and an item it does not have is written as a new part on save. Concurrent table ids that collide are renumbered on read. An entry keeps its `i` while the list order agrees with it, so untouched entries are never rewritten by a neighbour's edit (a rewrite would resurrect an entry a peer deleted at the same time); editing a conditional rule renumbers the sheet's priorities and does rewrite its siblings, so a concurrent delete of a sibling can lose to it. An older room without these maps leaves the local lists alone. Undo is the per-client UndoManager, so it covers these parts.

**PivotTables.** `xlsx:pivots` holds one entry per PivotTable (`xlsx/collab/pivot-spec.ts`): the whole `PivotTable` model, its definition, layout, display and style options, filters, groups, captions and the cached source fields and records, last writer wins per PivotTable. Creating, refreshing, changing fields, layout, totals, styles and filters therefore sync, and the output cells travel as ordinary cells (peers see what the author's refresh wrote). The part name and cache id are never shared; a remote change to a PivotTable a peer loaded from its file marks it dirty, so that peer's save writes it again from the model. A PivotTable whose shared form is over 4 Mi characters of JSON (`MAX_SHARED_PIVOT_CHARS`, `xlsx/pivot/share-limit.ts`) is not shared: it stays on its peer, collaborators do not see its definition, and its commands are disabled while shared with a reason. PivotTables joined the lists later, so they have their own stamp (`meta.pivots = 1`): a room written only by peers without it never clears a joiner's PivotTables. Unsupported imported PivotTables (outside the bounded profile) stay in the source package and are not shared.

**In-cell pictures.** A Place in Cell picture's cell entry carries `p: { h, a? }`, the SHA-256 of the picture's bytes and its alt text; the bytes live once per distinct picture in `xlsx:media` (`h -> { t: <MIME type>, b: <bytes> }`, `xlsx/collab/cell-pictures.ts`). Readers check that the bytes hash to `h`, are a PNG, JPEG or GIF the raster check accepts and match the declared type, then store them as a media part of their own package. A picture is shared up to 4 MiB (`MAX_SHARED_CELL_PICTURE_BYTES`); the editor refuses to place a larger one while shared, and a larger one loaded from a file reaches collaborators as its `#VALUE!` fallback only. `xlsx:media` is outside the undo scope and its entries are never deleted (an undo or a concurrent delete can never take bytes another cell names), so bytes of pictures no cell uses any more stay in the room. Floating pictures share the same map (below).

**Floating pictures.** `xlsx:pictures` is one more keyed list (`xlsx/collab/picture-spec.ts`): the whole `ImageObject` (anchor, name, alt text, crop, effects, frame format), last writer wins per picture, with `h`, the SHA-256 of its bytes, in place of its part name. The bytes go in `xlsx:media` beside the in-cell pictures, under the same checks (PNG, JPEG or GIF, at most 4 MiB, hash and type verified on read); a reader stores them as a media part of its own package. Inserting, moving, resizing, formatting and deleting a picture therefore sync, and Convert to Floating Picture works while shared. A picture the room cannot carry (EMF, BMP, TIFF, SVG originals, which stay with the peer that holds them while their raster fallback is shared, or a file over 4 MiB) stays on its peer, in its slot among the other drawings; inserting one while shared shows a notice that the picture is only on this device (`sharedPictureAccepted` in `xlsx/rich-values.ts`, the same rule the room applies). The anchor XML as read stays local too. Pictures inside a group are not shared (groups are not), so Group and Ungroup are disabled for charts and pictures while the workbook is shared.

**Sheet and workbook settings.** Each setting is one plain JSON entry of the sheet's `props` map, last writer wins per setting, so a filter edit and a concurrent page setup edit both survive (`xlsx/collab/settings.ts`): `af` (the AutoFilter, its column criteria and its sort, without the `filterColumn` XML as read, which stays with its peer and is written back while its criteria still match), `sort` (the sheet's saved sort), `freeze`, `split` (sizes only), `grid`, `heads`, `zeros`, `rtl` and `fx` (the view flags), `page` (page setup: orientation, paper, scaling, margins, print area, headers and footers), `print` (print options) and `prot` (sheet protection with its allowed actions and password hashes). The rows a filter hides travel as row entries, as before. Frozen panes and a split set at once by two peers resolve to the frozen panes on every peer. Zoom, the Normal / Page Layout / Page Break Preview mode, the scroll position, the split panes' scroll positions and the selection stay with each user, as their own window. `xlsx:book` holds the document properties (`props`; a custom property of a variant type the model keeps as XML stays with the peer that read it) and the workbook structure protection (`lock`: `{ on, h?, m? }`, the legacy and modern hashes). A change to a sheet setting re-reads only that sheet's settings (the props keys of the settings do not mark the sheet list dirty). Entries are validated on read (types, enumerations, string lengths, spin counts at most 10,000,000); a malformed one is left out, the local value stays and it is reported through `onLeftOut`. These, and the floating pictures, are read only from a room stamped `meta.settings = 1`, which every writer of this build sets, so a room written only by older builds leaves each peer's own settings and pictures alone. Undo is the per-client UndoManager, which also tracks `xlsx:book`. `mergeWorkbookSnapshots` leaves `xlsx:book` out of the map merge: the residual merge reconciles the properties, where save stamps are not edits.

**Not shared** (kept locally and saved as before, never sent): shapes, text boxes, SmartArt, form controls, slicers, 3D models, embedded documents and groups, pictures the room cannot carry (above), PivotTables over the size limit, outline settings, calculation settings, theme and named cell styles, header and footer pictures, the background picture and custom views. Cell `valueMetadata`/`cellMetadata` (pointers into the source package) are not shared either: an in-cell picture travels as its `p` reference, and other rich values (data types) reach collaborators as their cached fallback value.

**Honest limits.** Row and column inserts and deletes travel as the resulting cell moves (cells are keyed by address), so a concurrent edit to a moved cell lands at its old address. Formulas referencing a renamed or deleted sheet are rewritten by the peer that renamed or deleted it; a formula a collaborator typed concurrently with the old name keeps it. Cached values of dependent formulas are only refreshed in the room by the next structural write; peers always recalculate locally. `<xlsx-editor>` binds through it (the `collaboration` property and File > Share in `src/ui/src/xlsx/collaboration.ts`), routes undo through the binding while shared and paints remote selections laid out by `layoutRemoteSelections` (`xlsx/layout`).

## visio adapter (`ooxml-core/visio/collab`)

`<visio-viewer>` shares a drawing property by property instead of resending the package. The editor works on whole VSDX packages, so the mapping splits a package, merges the pieces in Yjs and rebuilds a package; the XML of each piece is kept as the text the editor wrote (no re-serialisation), which is why entries are XML strings and not decoded cell objects. Whitespace between elements is not kept.

Schema version 4 (top-level maps, entries are plain JSON replaced atomically per key):

| Map              | Key                                                                                       | Value                                                                                                                    |
| ---------------- | ----------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------ |
| `visio:meta`     | `v`, `pagesPath`, `pagesOpen`, `pagesClose`, `mastersPath`, `mastersOpen`, `mastersClose` | schema version; the `Pages` and `Masters` parts around their lists                                                       |
| `visio:pages`    | page key                                                                                  | `{ pos, id, back?, xml }` (the `Page` element)                                                                           |
| `visio:bodies`   | page key                                                                                  | `{ shell, rels?, b? }` (page part without shapes and connects, its relationships)                                        |
| `visio:shapes`   | `pageKey/shapeKey`                                                                        | `{ pos, parent?, open, b? }` (the opening tag of one `Shape`; nested shapes name a parent)                               |
| `visio:cells`    | `pageKey/shapeKey/<piece path>`                                                           | `{ pos, xml, r? }` for a leaf (`r`: id and shape key pairs the formula names), `{ pos, open }` for a section or row      |
| `visio:connects` | `pageKey/<from>.<cell>><to>.<cell>`                                                       | the `Connect` fields, shapes by key                                                                                      |
| `visio:dead`     | page key or `pageKey/shapeKey`                                                            | `true` (tombstone)                                                                                                       |
| `visio:masters`  | master key                                                                                | `{ pos, id, xml, part, rels?, b? }` (one master: list element, its part without shapes and connects as base64, its rels) |
| `visio:renum`    | page key, `m~<master key>` or `<scope>/<shape key>`                                       | `{ i?: [from, to], m?: [from, to] }` (a persisted renumbering of an id or `Master` reference)                            |
| `visio:media`    | `<sha-256>\|<part path>`                                                                  | `{ path, hash, ct, d, b? }` (one media part and its declared content type)                                               |
| `visio:blobs`    | sha-256 hex                                                                               | base64 of the media bytes, stored once per hash                                                                          |
| `visio:parts`    | part path                                                                                 | base64 of every other part                                                                                               |

The shapes of a master's content (`MasterContents`) are stored like page shapes, in `visio:shapes`, `visio:cells` and `visio:connects`, with the master scope `m~<master key>` in place of the page key; the master entry keeps only its attributes, its relationships and the rest of the part. Edits inside one master therefore merge per cell. Piece paths inside a shape: `c/<N>` (a top-level Cell), `s/<N[:IX]>` (a Section's opening tag), `s/<sec>/c/<N>` and `s/<sec>/r/<IX|N>` (a Cell and a Row of a section), `s/<sec>/r/<row>/c/<N>` (a Cell of a row), `x/<Name>#<k>` (Text, Data, ForeignData and any other child, whole). The rebuilt shape lists its pieces by `pos` (ties by path), so every peer serialises it identically.

**Schema version rule.** `meta.v` must equal `SCHEMA_VERSION` (4). A peer that finds any other version in a room, older or newer, refuses with a `SchemaVersionError`, reports it once through `onError`, and stays inert for that room: it never writes to it and never rebuilds the drawing from it. There is no migration: a version 1 room holds one entry per whole shape, which this schema cannot merge. Version 3 changed what a master entry holds and added `visio:renum`; version 4 added `r` to cell entries and made the renumbering records claim the id a shape keeps, so a version 2 or 3 room is refused too. A version 1 build that meets a newer room does not check the version and sees pages without shapes, so upgrade every peer of a room together.

`bindDrawingSession(session, editor, { seed, onError, schedule })` takes a DOM-free `DrawingEditor` (export bytes, apply a remote package, subscribe to local changes and idleness). A local edit writes only entries that differ from what this peer last wrote or applied (its baseline, compared in a serialisation-independent form), so a collaborator's change not yet applied here is never overwritten by a stale copy. Anyone else's transaction, and this binding's own undo, rebuild the package from the room and hand it to the editor outside its history. Undo is a `Y.UndoManager` tracking only the local edit origin. An empty room is seeded once the session can write (not with `seed: false`, i.e. `intent: 'join'`); a non-empty room is adopted and replaces the drawing opened before joining. Seeding derives keys from the drawing's ids (`s<id>`) so two peers opening the same file agree; later items get minted keys (`<client>.<n>`).

Conflict rules:

- Different shapes, pages or properties of one shape (cells, rows, sections, text): both survive. The same cell or piece: one value, the same on every peer (Yjs key order).
- Delete wins for pages and shapes: removing one writes a tombstone that a concurrent edit cannot undo (the shape's cells and nested shapes go with it). Undo of the delete removes the tombstone. A cell, master or media entry that one peer deletes and another edits at the same time keeps the edit (no tombstone, so a cell can be removed and added again).
- Order is a fractional `pos` per container; a move rewrites only the moved item, ties break by key.
- Ids: shapes (nested ones too, and the shapes inside masters), masters and pages that two peers numbered alike are made unique on read, by a rule that depends on the room's content only: an item whose id is persisted in `visio:renum` keeps it and is visited first; the others are visited in key order, the first keeps its id and each later one takes the next number above the maximum (`BackPage` follows for pages). A peer that can write then persists the result (a fix-up, below), after which the ids no longer depend on what is added later.
- Fix-up: after a rebuild, a peer that can write persists every renumbering it computed, in one transaction with `VISIO_FIXUP_ORIGIN`. Both the item that moved (`i: [from, to]`) and the item that kept the contested id (a claim, `i: [id, id]`) are written, and the `Master` reference of shapes written with a renumbered master. A claim is what stops an add that was concurrent with the collision, numbered alike and sorting first by key from taking the id: once persisted, a renumbering is never contradicted by content that arrives later. The write is a pure function of the room, so two peers writing it at the same time write equal values and converge. It is not a local edit: it is not in either user's undo history (the id lives in `visio:renum`, not in the entry the author wrote, so undoing the author's add still removes the whole item). Fix-ups only write `visio:renum`; no cell entry is ever rewritten.
- Formulas naming a shape: a cell entry whose `F` attribute contains `Sheet.<id>` records, in `r`, the key of the shape each id meant to its author (taken from the author's own package when the edit is written). The reader writes the final id of that shape into the formula it hands the editor, so a formula follows its target whatever happens to the numbers, in shapes of any batch and whether written before, during or after a collision. The room keeps the author's entry untouched, so the author's undo (or a collaborator's overwrite of the cell) reverts it normally; the editor's copy is the resolved text, which is also the peer's baseline, so it is never mistaken for a local edit. Not resolved: a reference whose target has no key in the author's package (a dangling or cross-page `Sheet.<n>`), text content containing `Sheet.<n>`, and `Master` inside master parts.
- Whole-part, last write wins: styles, theme, document settings, data, content types, the document's relationships and every other part not named above. Kept local: `windows.xml` and the thumbnail. Not shared: undo history, selection (presence is separate).

Rebuild cost: remote transactions that arrive before the scheduled flush (a zero-delay timer, injectable with `schedule`) share one rebuild; a rebuild whose resolved drawing has the same signature as the one last applied (and an unchanged editor version) is skipped; the serialised part of an unchanged page is reused from a cache. The package is written as a stored ZIP by a small writer (`zip-store.ts`) that keeps the CRC-32 of every part whose bytes did not change, so unchanged parts are copied, not re-checksummed. The binding tells the editor which pages changed (`applyRemote(bytes, { pages })`) when the page list, masters, media and shared parts are those it last applied and the editor was not edited since (the signature of everything but page content, `baseSignature`, and the version of the editor are unchanged); otherwise it passes nothing and the editor reads the whole package. The viewer controller then reads only those pages (`parseVsdx(bytes, { pages })`, in the same isolated worker) and splices them into the open document with `mergeVisioPages`, which reuses every other page as the same object. The document-level data (colours, fonts, themes, styles, masters) that shape inheritance needs is kept between such reads (`ParseVsdxOptions.documentCache`): the worker that reads pages stays for the next page read, and reuses the data when every part it was read from (judged by the CRC-32 and size their ZIP entries declare) and the options are the same, restoring the limit counters the read would have consumed and replaying its diagnostics; otherwise it reads them again. The worker is released by a whole read, a failure, a timeout, a cancel or `destroy()`. The controller reads the whole package when the merge cannot match a whole read (a page that is missing, more shapes than the shape limit, diagnostics it cannot place or a diagnostics limit that might apply) or when the page read fails.

Limits: whitespace between elements is dropped; a shape without an `ID` is not shared; a page part without a splittable `Shapes` list is shared as an opaque shell; two peers that persist a renumbering while a third add is still unseen can write different fix-ups for a moment; the room settles on the next read (a duplicate persisted id is resolved by key order, so an id persisted concurrently with a lower-keyed add can still move once); a formula is rewritten only for ids the author's package could name, and is never rewritten when the target was deleted; changes to the page list, masters, styles, theme, document settings and media always read the whole package, as does the first drawing a joiner adopts and the first remote change after a local edit; blobs are never deleted, so bytes of removed media stay in the room (not garbage-collected, like the asset entries above), which also means a media delete racing an add of the same bytes cannot lose them. No Office parity claim: the result is checked by re-parsing with this package's own reader.
