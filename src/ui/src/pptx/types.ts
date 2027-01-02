import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
/**
 * Framework-agnostic public types shared by the viewer bindings.
 *
 * These were duplicated in the React (`types-ui.ts`) and Vue (`viewer/types.ts`)
 * packages; this is the canonical copy. Each binding layers its own
 * framework-specific prop/event/handle types on top of these.
 */

import type { ProviderFactory, WebrtcOptions, WriteBackRetry } from 'ooxml-core/collab';
import type { PptxAiBridge } from './ai/bridge';
import type { ExternalCollaborationSession } from './render/collaboration-external-session';
import type { CollaborationMediaOptions } from './render/collaboration-sync';
import type { ElementUpdate, ElementUpdateOptions } from './render/element-update-batch';
import type { PptxSaveAcknowledgement, PptxSaveSnapshot } from './render/controller/save-revision';
import type { RibbonDrawTool } from './render/ribbon-draw-state';

/** Canvas dimensions in pixels. */
export interface CanvasSize {
	width: number;
	height: number;
}

// ---------------------------------------------------------------------------
// Viewer mode
// ---------------------------------------------------------------------------

/** Viewer interaction mode: read-only, edit, presentation, or master-view. */
export type ViewerMode = 'preview' | 'edit' | 'present' | 'master';

// ---------------------------------------------------------------------------
// Imperative viewer API
// ---------------------------------------------------------------------------

/**
 * Framework-agnostic imperative API contract for the PowerPoint viewer.
 *
 * Each binding (React `forwardRef` handle, Vue `defineExpose`, Angular public
 * methods) implements this interface so consumers get a consistent progressive
 * API regardless of framework.
 */
export interface PowerPointViewerAPI {
	// -- Serialisation --
	/** Serialise the current presentation to `.pptx` bytes. */
	getContent: () => Promise<Uint8Array>;

	// -- Navigation --
	/** Navigate to a specific slide by zero-based index. */
	goTo: (slideIndex: number) => void;
	/** Navigate to the previous slide. */
	goPrev: () => void;
	/** Navigate to the next slide. */
	goNext: () => void;

	// -- Undo / redo --
	/** Undo the last editing action. No-op when nothing to undo. */
	undo: () => void;
	/** Redo the last undone action. No-op when nothing to redo. */
	redo: () => void;
	/** Whether an undo action is available. */
	canUndo: () => boolean;
	/** Whether a redo action is available. */
	canRedo: () => boolean;

	// -- Zoom --
	/** Get the current zoom level (1 = 100%). */
	getZoom: () => number;
	/** Set the zoom level (clamped to min/max bounds). */
	setZoom: (level: number) => void;
	/** Zoom in by one step. */
	zoomIn: () => void;
	/** Zoom out by one step. */
	zoomOut: () => void;
	/** Reset zoom to 100%. */
	zoomReset: () => void;

	// -- Mode --
	/** Get the current viewer mode. */
	getMode: () => ViewerMode;
	/** Switch the viewer mode (e.g. 'edit', 'preview', 'present'). */
	setMode: (mode: ViewerMode) => void;

	// -- Active slide --
	/** Get the zero-based active slide index. */
	getActiveSlideIndex: () => number;
	/** Set the active slide by zero-based index (alias of goTo). */
	setActiveSlideIndex: (index: number) => void;
	/** Get the total number of slides. */
	getSlideCount: () => number;
	/** Whether the document has unsaved changes. */
	isDirty: () => boolean;

	// -- Host persistence (revision-aware Save) --
	/**
	 * The revision of the document as it is now: a positive integer that changes after every
	 * edit. Pair it with {@link acknowledgeSave}.
	 */
	getSaveRevision: () => number;
	/**
	 * Serialise the presentation for the host to persist, tagged with the revision it was taken
	 * at. Unlike a viewer-driven Save it leaves the document dirty and fires no save event; the
	 * host calls {@link acknowledgeSave} with `revision` once the bytes are stored.
	 */
	getSaveSnapshot: () => Promise<PptxSaveSnapshot>;
	/**
	 * Tell the viewer the host persisted a snapshot. The document becomes clean (and its
	 * crash-recovery copy is dropped, unless the user chose to keep it) only when `revision` is
	 * still the current one; edits made while the host was saving stay dirty, a revision older
	 * than one already acknowledged is ignored, and nothing reloads or resets undo history. A
	 * failed save is simply not acknowledged. Returns what happened.
	 */
	acknowledgeSave: (revision: number) => PptxSaveAcknowledgement;
	/**
	 * Turns the live changes of the open presentation on or off, as the AutoSave switch in the title
	 * bar does: off stops showing what others store as well as saving by itself. Does nothing for a
	 * storage without `live`. The choice also holds when the live changes are still loading.
	 */
	setLiveEnabled: (isEnabled: boolean) => void;

	// -- Drawing --
	/** The drawing tool in use; `'select'` when nothing is being drawn. */
	getActiveTool: () => RibbonDrawTool;
	/**
	 * Pick a drawing tool, as the Draw tab does, so a host can draw from its own toolbar. The Draw
	 * tab follows. A drawing tool is refused while the viewer may not edit; `'select'` never is.
	 */
	setActiveTool: (tool: RibbonDrawTool) => void;
	/** Colour of the next pen, highlighter and freeform strokes (`#rrggbb`); others are ignored. */
	setDrawingColor: (color: string) => void;
	/** Width of the next strokes in slide pixels, at least 1. */
	setDrawingWidth: (width: number) => void;

	// -- AI --
	/**
	 * The bridge the built-in assistant reads and edits the open deck through, for a host with an
	 * assistant of its own. It works without the `ai` option and is safe to keep: it always reads
	 * the open deck. Each write is one undo step, and is ignored while the viewer may not edit.
	 */
	getAiBridge: () => PptxAiBridge;

	// -- Slide access --
	/**
	 * Get the full slide array. Returns the actual `PptxSlide[]` from the
	 * internal model with full type information (elements, notes, transitions,
	 * animations, etc.). The returned reference is a snapshot; mutations are
	 * not reflected back unless done via the manipulation methods.
	 *
	 * `layoutPath` is the part in the open file with the layout a slide is shown on. In a shared
	 * deck it starts with `room-layout:` while the layout a co-author chose is not in this file yet.
	 */
	getSlides: () => readonly PptxSlide[];
	/** Get a single slide by zero-based index, or undefined if out of range. */
	getSlide: (index: number) => PptxSlide | undefined;
	/** Get the currently active slide. */
	getActiveSlide: () => PptxSlide | undefined;

	// -- Slide manipulation --
	/** Add a blank slide after the given index (or at end if omitted). */
	addSlide: (afterIndex?: number) => void;
	/** Delete slides at the given zero-based indexes. At least one slide is kept. */
	deleteSlides: (indexes: number[]) => void;
	/** Duplicate slides at the given zero-based indexes. */
	duplicateSlides: (indexes: number[]) => void;
	/** Move a slide from one position to another. */
	moveSlide: (fromIndex: number, toIndex: number) => void;
	/** Toggle the hidden flag on slides at the given indexes. */
	toggleHideSlides: (indexes: number[]) => void;

	// -- Element access --
	/**
	 * Get the elements on a slide. Defaults to the active slide when
	 * `slideIndex` is omitted. Returns the full `PptxElement[]` with
	 * all type-specific properties intact.
	 */
	getElements: (slideIndex?: number) => readonly PptxElement[];
	/** Get a single element by ID from the active slide (or a specified slide). */
	getElementById: (elementId: string, slideIndex?: number) => PptxElement | undefined;

	// -- Element manipulation --
	/**
	 * Append and select a deep copy on the active ordinary editable slide.
	 * Assigns fresh element IDs without offsetting the supplied geometry.
	 * Returns the new root ID, or undefined when insertion is unavailable.
	 * Uses normal Undo/Redo grouping. Models must be self-contained or refer to
	 * assets in this document; this does not import foreign PPTX relationships.
	 */
	addElement: (element: PptxElement) => string | undefined;
	/**
	 * Update one or more properties of an element by ID on the active slide.
	 * Accepts a `Partial<PptxElement>` patch (e.g. `{ x: 100, width: 300 }`).
	 */
	updateElement: (elementId: string, updates: Partial<PptxElement>) => void;
	/** Atomically patch ordinary slide elements as one independent undo step. Rejects invalid batches. */
	updateElements: (
		updates: readonly ElementUpdate[],
		options?: ElementUpdateOptions,
	) => Promise<void>;
	/** Delete elements by their IDs from the active slide. */
	deleteElements: (elementIds: string[]) => void;
	/**
	 * Duplicate an element on the active slide.
	 * Returns the new element's ID, or undefined if the source was not found.
	 */
	duplicateElement: (elementId: string) => string | undefined;

	// -- Selection --
	/** Get the IDs of currently selected elements. */
	getSelectedElementIds: () => string[];
	/** Programmatically select elements by their IDs. */
	selectElements: (ids: string[]) => void;
	/** Clear the current selection. */
	clearSelection: () => void;
}

// ---------------------------------------------------------------------------
// Event types
// ---------------------------------------------------------------------------

/**
 * Union of all events the viewer can emit. Used by the `on()` / `off()`
 * subscription API when a binding supports it, and as documentation of what
 * callback props / emits are available.
 */
export interface ViewerEventMap {
	/** Active slide changed. */
	'active-slide-change': number;
	/** Dirty state toggled. */
	'dirty-change': boolean;
	/** Content changed (serialised bytes). */
	'content-change': Uint8Array;
	/** Viewer mode changed. */
	'mode-change': ViewerMode;
	/** The Draw tab's tool changed, by the user or through `setActiveTool`. */
	'active-tool-change': RibbonDrawTool;
	/** Zoom level changed. */
	'zoom-change': number;
	/** Element selection changed. */
	'selection-change': string[];
	/** Total slide count changed. */
	'slide-count-change': number;
	/** A slide was added (index of new slide). */
	'slide-added': number;
	/** Slides were deleted (indexes that were removed). */
	'slides-deleted': number[];
	/** A slide was moved (from, to). */
	'slide-moved': { from: number; to: number };
	/** An element was updated (element ID). */
	'element-updated': string;
	/** Elements were deleted (element IDs). */
	'elements-deleted': string[];
	/** An element was added (element ID). */
	'element-added': string;
	/** Presentation mode started. */
	'present-start': void;
	/** Presentation mode ended. */
	'present-end': void;
}

/** Collaboration role within a session. */
export type CollaborationRole = 'owner' | 'collaborator' | 'viewer';

/**
 * Collaboration transport.
 *
 * - `'websocket'` (default): y-websocket against `serverUrl`.
 * - `'webrtc'`: y-webrtc peer-to-peer; needs no document server. Peers meet
 *   through the `signaling` servers (WebRTC signaling only, no document data)
 *   and same-browser tabs additionally sync via BroadcastChannel even without
 *   any signaling server, which makes this mode usable from static hosting.
 */
export type CollaborationTransport = 'websocket' | 'webrtc';

/** How the local user entered a collaboration session. */
export type CollaborationSessionIntent = 'create' | 'join';

/**
 * Real-time collaboration configuration.
 *
 * The same shape is accepted by every framework binding. A host may also pass the
 * shared `CollaborationOptions` contract (`session`, `user`, `intent`) that Word, Excel
 * and Visio take; see `CollaborationInput` and `resolveCollaborationConfig`. A host
 * `CollabSession` from `ooxml-core/collab` is borrowed (never destroyed) and becomes
 * `externalSession`. A `provider`, or a room with neither `serverUrl` nor `transport: 'webrtc'`
 * (a BroadcastChannel between windows of this browser), is opened by the viewer as a session it
 * owns and destroys; see `openOwnedCollaboration`.
 */
export interface CollaborationConfig {
	/** Unique identifier for the collaboration room (alphanumeric, hyphens, underscores). */
	roomId: string;
	/**
	 * WebSocket server URL for the Yjs provider (e.g. "wss://collab.example.com").
	 * Ignored (may be empty) for `externalSession` or when `transport` is `'webrtc'`.
	 */
	serverUrl: string;
	/** Transport to use. Defaults to `'websocket'`. */
	transport?: CollaborationTransport;
	/**
	 * Use the host's document, awareness and transport instead of creating a
	 * provider. Transport, serverUrl, signaling and authToken are ignored. The
	 * viewer only detaches its listeners and presence on stop; it never destroys
	 * these resources. Keep this object stable and report readiness via subscribe.
	 */
	externalSession?: ExternalCollaborationSession;
	/**
	 * Storage for new or replaced media in a borrowed session. Room writes wait for storage.
	 * Keep its functions stable: a different `storeMedia` cancels an upload in progress.
	 */
	hostMedia?: Omit<CollaborationMediaOptions, 'localMediaUrl' | 'storage'> & {
		onWriteError(error: unknown): void;
	};
	/**
	 * Draw path-only pictures from the backing package of a borrowed session. The host
	 * initializes the empty room with `preparePackageSlides`; the viewer does not seed it.
	 * All participants must open the same backing package, even after a room is restored.
	 * Does not store new media or change the shared slide model.
	 */
	packageBackedMedia?: boolean;
	/**
	 * A provider factory of your own (the shared `CollaborationOptions.provider`). Wins over
	 * `serverUrl`; the viewer creates and destroys the session around it.
	 */
	provider?: ProviderFactory;
	/**
	 * Peer-to-peer over the host's own `y-webrtc` class (the shared `CollaborationOptions.webrtc`).
	 * After `provider`, before `serverUrl`; the viewer creates and destroys the session around it,
	 * with `authToken` as the room password unless `webrtc.password` is set.
	 */
	webrtc?: WebrtcOptions;
	/**
	 * WebRTC signaling server URLs (only used when `transport` is `'webrtc'`).
	 * Defaults to y-webrtc's built-in public signaling list. Same-browser tabs
	 * sync via BroadcastChannel regardless of signaling availability.
	 */
	signaling?: string[];
	/**
	 * The session secret of a `'webrtc'` session (`createShareSecret` in `ooxml-core/collab`),
	 * required there. Its hash names the signaling room and it is the y-webrtc password, so the
	 * signaling servers see neither `roomId` nor clear signaling data; `roomId` is then only the
	 * name users see. Invitation links carry it in their `#key=` fragment, and
	 * `buildCreateCollaborationConfig` and `buildBroadcastConfig` generate one.
	 */
	secret?: string;
	/** Display name for the local user. */
	userName: string;
	/** Avatar URL for the local user (optional). */
	userAvatar?: string;
	/** Hex colour for the local user's cursor/presence indicator. */
	userColor?: string;
	/** Optional authentication token sent with the WebSocket handshake; `transport: 'webrtc'` uses `secret`. */
	authToken?: string;
	/** Role in the session; defaults to `'collaborator'`. */
	role?: CollaborationRole;
	/**
	 * Whether this client created the room or joined an existing room. A `join`
	 * session never writes the deck it opened with (a placeholder until the
	 * room's slides arrive) into the room: it writes only after it adopted the
	 * room's slides, or after the user opened a deck of their own. Hosts can also
	 * use it to avoid publishing local file bytes when handling a join request.
	 * Omitted values retain the create-session behaviour.
	 */
	sessionIntent?: CollaborationSessionIntent;
	/**
	 * Elected-writer write-back callback (Area 3 of the C3 hardening plan).
	 *
	 * When the local user has `role: 'owner'`, the binding debounces changes and
	 * serializes the current Y.Doc state to a PPTX byte array, then calls this
	 * callback so the host can persist the snapshot. Only one writer (the owner)
	 * does this; other collaborators never trigger write-back, eliminating the
	 * last-save-wins problem.
	 *
	 * Return a promise to acknowledge durable storage: the viewer reports `saving`, `saved` or
	 * `failed` in `collaborationState.writeBack` and retries a rejection as `writeBackRetry`
	 * says. A plain return counts as acknowledged at once. A pending write-back is flushed on
	 * `pagehide` and when the page is hidden, but browsers do not wait for asynchronous work
	 * then: a write that needs a network round trip should use `navigator.sendBeacon` or
	 * `fetch(url, { keepalive: true })` to survive a close.
	 */
	onWriteBack?: (bytes: Uint8Array) => void | Promise<void>;
	/**
	 * Debounce delay (ms) between the last Y.Doc change and the write-back
	 * invocation. Defaults to 5000 ms. Set to 0 to write back on every change
	 * (not recommended for large documents).
	 */
	writeBackDebounceMs?: number;
	/** Retries of a rejected `onWriteBack` with exponential backoff. Default: none. */
	writeBackRetry?: WriteBackRetry;
	/**
	 * Origins allowed to make an embedded viewer leave its room with the
	 * `COLLAB_LEAVE_MESSAGE` `postMessage`. Defaults to the viewer's own origin;
	 * a host page on another origin names its origin here (`'*'` accepts any).
	 * Only the embedding window may send the message, whatever its origin.
	 */
	leaveMessageOrigin?: string | readonly string[];
}
