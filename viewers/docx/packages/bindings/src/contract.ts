// The Word binding contract: the props every adapter forwards to `<docx-editor>` and how, the
// element events it re-emits and the handle it exposes. The adapters are generated from or checked
// against `EDITOR_CONTRACT` (`contract-parity.test.ts`); the machinery is `ooxml-ui/bindings`.
import {
	normalizeRibbonActions,
	type DocxCollaborationOptions,
	type DocxCollaborationState,
	type DocumentView,
	type DocxDecoration,
	type DocxDocumentLoadDetail,
	type DocxEditorElement,
	type DocxEditorMode,
	type DocxModeChangeDetail,
	type DocxFieldShading,
	type DocxEditorEventDetail,
	type DocxEditorEventName,
	type EditorLocaleInput,
	type EditorTheme,
	type EditorThemeMode,
	type DocxSelectionRange,
	type FieldSelection,
	type FileCommandDetail,
	type HostFontsOption,
	type LiveStatus,
	type PageChangeDetail,
	type ReadAloudOptions,
	type ReviewDisplayMode,
	type RibbonAction,
	type RibbonActionInput,
	type RibbonAddInCommandDetail,
	type RibbonAddInTab,
	type WordCustomization,
	type OnlineVideoSearchProvider,
	type WordBuildingBlocksStore,
	type WordFieldFileSource,
} from 'docx-web-component';
import type { signature } from 'ooxml-core/opc';
type PackageSigner = signature.PackageSigner;
import type { ClockFieldDefaults, DocumentModel, DocxLoadLimits } from 'docx-core';
import type { CloudFileProvider, CloudOpenedFile, DocumentStorage } from 'ooxml-core/embedding';
import {
	sameHostFonts,
	contractOptions,
	deferredHandle as kitDeferredHandle,
	eventArgs,
	eventOptions as mapEventOptions,
	pickProps,
	readOnlyChange,
	sameList,
	shallowEqual,
	svelteHandlerName,
	type BindingContract,
} from 'ooxml-ui/bindings';
import { EDITOR_STATE, type WordEditorState } from './editor-state';

/** Editor state a framework passes down as props. */
export interface EditorProps {
	// Framework props are `T | undefined` when unset, so `undefined` means "not provided".
	documentModel?: DocumentModel | undefined;
	readOnly?: boolean | undefined;
	/** Interface language: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko`, or a tag such as `de-DE` that maps to one. */
	locale?: EditorLocaleInput | undefined;
	/** `light`, `dark`, or `auto` (default) to follow the OS color scheme. */
	theme?: EditorThemeMode | undefined;
	/**
	 * Name shown in the title bar and used by Save and Download (default `Document1.docx`). Forwarded
	 * when the prop changes, so File > Open can rename the document without being reverted.
	 */
	fileName?: string | undefined;
	/** Author recorded on tracked changes and comments. Default `Author`. Forwarded when it changes. */
	reviewAuthor?: string | undefined;
	/** Display mode for tracked changes. Default `all`. Forwarded when it changes. */
	reviewDisplay?: ReviewDisplayMode | undefined;
	/** Token overrides applied as `--dve-*` custom properties. Forwarded when its values change. */
	themeColors?: Partial<EditorTheme> | undefined;
	/** Left rail of page thumbnails (needs Print Layout). Default false. */
	showThumbnails?: boolean | undefined;
	/**
	 * Each body field is one unit whose result cannot be edited: a click selects the whole field,
	 * Backspace or Delete removes it whole. Default false.
	 */
	atomicFields?: boolean | undefined;
	/**
	 * Print Layout shades the text of every body content control the reader can type in (no lock or
	 * `sdtLocked`, not inside a content-locked control); not while read-only or restricted to reading
	 * or comments. Default false.
	 */
	highlightEditableControls?: boolean | undefined;
	/**
	 * Character formatting (bold, a colour, a font, the Font dialog effects) may be added or removed
	 * inside content-locked controls, except hidden text; typing, deleting and paragraph changes stay
	 * refused. Default false.
	 */
	contentLockAllowsFormatting?: boolean | undefined;
	/**
	 * Word's Field shading, display only: Print Layout shades body fields `'always'` or only those
	 * the selection touches (`'selected'`). Default `'never'`.
	 */
	fieldShading?: DocxFieldShading | undefined;
	/**
	 * Display only: Print Layout covers each target's text (as `reveal()` names it) with one box per
	 * line, or one over all its lines with `box: 'block'`, carrying `className`, also a CSS part.
	 * Default none.
	 */
	decorations?: readonly DocxDecoration[] | undefined;
	/**
	 * Read Aloud behaviour. `stopOnEdit` (default false) also stops playback when the document is
	 * edited; replacing or reloading the document and unmounting always stop it.
	 */
	readAloud?: ReadAloudOptions | null | undefined;
	/** Ribbon visibility. Default true. */
	showToolbar?: boolean | undefined;
	/** Ribbon controls to hide, by stable id (`RIBBON_ACTION_IDS`). Old English labels still work but warn. */
	hiddenActions?: readonly RibbonActionInput[] | undefined;
	/** Tabs the host adds after Word's own, as an Office add-in does. */
	ribbonAddIns?: readonly RibbonAddInTab[] | undefined;
	/**
	 * Shares the loaded document in a room while set; `null` leaves (see `DocxCollaborationOptions`).
	 * Forwarded only when the object changes, so pass a stable object, not a new literal per render.
	 */
	collaboration?: DocxCollaborationOptions | null | undefined;
	/**
	 * Host-owned storage: File > Save and Save As go to `storage.save()` instead of a download, and
	 * File > Open to `storage.open()` when it has one. `file-command` still fires first.
	 */
	storage?: DocumentStorage | null | undefined;
	/**
	 * Cloud places for File > Open (OneDrive and the like): "This device" plus one place per
	 * provider. A file opened from a place saves through its own storage until another document
	 * loads, and is read-only when the provider says it cannot be edited. Forwarded when the array
	 * changes, so keep it stable; `null` or omitted removes the places.
	 */
	fileProviders?: readonly CloudFileProvider[] | null | undefined;
	/** Host names of the video sites Insert > Online Video may embed; the command is hidden without any. */
	onlineVideoHosts?: readonly string[] | null | undefined;
	/** The host's video search for Insert > Online Video (bring your own); `null` or omitted removes it. */
	onlineVideoSearch?: OnlineVideoSearchProvider | null | undefined;
	/** The host's store for building blocks shared by every document; `null` or omitted keeps them per document. */
	buildingBlocksStore?: WordBuildingBlocksStore | null | undefined;
	/** Opens the files INCLUDETEXT and INCLUDEPICTURE name; `null` or omitted keeps their saved results. */
	fieldFileSource?: WordFieldFileSource | null | undefined;
	/** The host's signing key for Sign (a certificate and a sign function); `null` or omitted disables signing. */
	documentSigner?: PackageSigner | null | undefined;
	/**
	 * Font files the host supplies (`{ family, data, bold?, italic? }` as `exportDocxPdf` takes them,
	 * a `FontFace`, or `{ family, src }`): registered before a loaded document is first laid out,
	 * measured and drawn with, embedded by the PDF export, and laid out again when they change. A
	 * new array of the same entries is not a change. `null` or omitted registers none.
	 */
	fonts?: HostFontsOption | undefined;
	/** Host DATE and TIME pictures for Print Layout, Update Fields and PDF export. */
	clockDefaults?: ClockFieldDefaults | undefined;
	/** Package limits for subsequent DOCX loads. */
	limits?: DocxLoadLimits | undefined;
	/**
	 * Host customisation (`WordCustomization`): `capabilities`, `backstage.extraPages` and
	 * `contextMenu.extraCommands`. Forwarded when the object changes, so keep it stable (memoise
	 * it); `null` or omitted restores the defaults.
	 */
	customization?: WordCustomization | null | undefined;
}
/** Editor callbacks; each is the framework-neutral form of one entry in `EDITOR_EVENT_NAMES`. */
export interface EditorEventOptions {
	onDocumentChange?: ((model: DocumentModel) => void) | undefined;
	onDocumentError?: ((error: Error) => void) | undefined;
	onPageChange?: ((detail: PageChangeDetail) => void) | undefined;
	onDirtyChange?: ((dirty: boolean) => void) | undefined;
	/**
	 * A File command (new, open, save, saveAs, export, exportText, print, share) is about to run. The
	 * event is cancelable: call `event.preventDefault()` to take the command over yourself.
	 */
	onFileCommand?: ((event: CustomEvent<FileCommandDetail>) => void) | undefined;
	/**
	 * A non-fatal notice, such as a print layout that could not be produced faithfully. The editor
	 * shows what a co-author's content lost in a bar of its own; call `event.preventDefault()` to
	 * show that message yourself instead.
	 */
	onDocumentWarning?: ((message: string, event: CustomEvent<string>) => void) | undefined;
	/**
	 * The user toggled Editing / Viewing, `readOnly` changed or a collaboration role changed.
	 * `readOnly` is the effective value. A parent that syncs the `readOnly` prop from this callback
	 * must store `detail.hostReadOnly`, never `readOnly`, or a `viewer` role lock would be
	 * written into the host's setting.
	 */
	onReadOnlyChange?:
		| ((
				readOnly: boolean,
				detail: { readOnly: boolean; locked: boolean; hostReadOnly: boolean },
		  ) => void)
		| undefined;
	/** A ribbon control was activated. */
	onRibbonAction?: ((detail: RibbonAction) => void) | undefined;
	/** The user changed which ribbon commands are shown (File > Customize Ribbon); persist the ids. */
	onRibbonCustomize?: ((ids: readonly string[]) => void) | undefined;
	/** A command of a host tab (`ribbonAddIns`) was chosen. */
	onRibbonAddIn?: ((detail: RibbonAddInCommandDetail) => void) | undefined;
	/** Sharing started, stopped, reconnected or the people in the room changed. */
	onCollaborationChange?: ((state: DocxCollaborationState) => void) | undefined;
	/** The selection came onto another body field (a click in it, or a selection of it). */
	onFieldSelect?: ((field: FieldSelection) => void) | undefined;
	/** The body selection moved, in the positions the automation tools take; null outside body paragraphs. */
	onSelectionChange?: ((range: DocxSelectionRange | null) => void) | undefined;
	/**
	 * A document is shown and ready (`load()`, File > Open, a cloud file, or an assigned
	 * `documentModel`): the handle's page count, zoom and selection now describe it.
	 */
	onDocumentLoad?: ((detail: DocxDocumentLoadDetail) => void) | undefined;
	/** Live changes of the open file (`DocumentStorage.live`) started, or their state changed. */
	onLiveStatus?: ((status: LiveStatus) => void) | undefined;
	/** The zoom changed, in percent. */
	onZoomChange?: ((percent: number) => void) | undefined;
	/** The editing mode (`edit` or `view`) or the document view (Print Layout, Draft...) changed. */
	onModeChange?: ((detail: DocxModeChangeDetail) => void) | undefined;
}
/**
 * The standard lifecycle callbacks every product binding offers (`ooxml-ui/bindings`). Word's own
 * names stay: `onLoad` is `onDocumentLoad` and `onError` is `onDocumentError` under the shared
 * names; `onDirtyChange`, `onModeChange`, `onZoomChange` and `onSelectionChange` are Word's.
 */
export interface EditorLifecycleOptions {
	/** Called once with the handle, right after the editor is mounted (before a document loads). */
	onReady?: ((handle: EditorHandle) => void) | undefined;
	/** The shared name of `onDocumentLoad`. */
	onLoad?: ((detail: DocxDocumentLoadDetail) => void) | undefined;
	/** The shared name of `onDocumentError`. */
	onError?: ((error: Error) => void) | undefined;
}
export interface EditorOptions extends EditorProps, EditorEventOptions, EditorLifecycleOptions {}

export interface EditorHandle {
	readonly element: DocxEditorElement;
	load(input: Uint8Array | ArrayBuffer): Promise<void>;
	/** The saved document as a Blob. Does not clear `dirty`; call `markClean()` after persisting it. */
	save(): Promise<Blob>;
	/** Saves and downloads in the browser, then marks the document clean. */
	download(fileName?: string): Promise<void>;
	markClean(): void;
	/**
	 * Opens a file got from a `CloudFileProvider` (the host's own picker or a start page) the way File >
	 * Open > OneDrive does: its name, read-only state and storage for Save. Asks first when there are
	 * unsaved changes; `load` never asks.
	 */
	openCloudFile(file: CloudOpenedFile): Promise<void>;
	/**
	 * Turns AutoSave and live changes of the open file on or off, as the switch in the title bar does.
	 * They are on for each file whose storage has `live`; for any other this does nothing.
	 */
	setLiveEnabled(isEnabled: boolean): void;
	readonly dirty: boolean;
	/** The page Print Layout shows (from 1); 1 in a view without pages. */
	getPage(): number;
	/** Print Layout's page count (approximate pagination, not Word's); 1 without pages. */
	getPageCount(): number;
	/** Scrolls Print Layout to `page` (from 1, clamped); false in a view without pages. */
	goToPage(page: number): boolean;
	nextPage(): boolean;
	previousPage(): boolean;
	/** The zoom in percent (100 is actual size). */
	getZoom(): number;
	/** Zooms to `percent`, clamped to 25 to 200; false for a value that is not a number. */
	setZoom(percent: number): boolean;
	zoomIn(): boolean;
	zoomOut(): boolean;
	/** Undoes the last edit; false when there was nothing to undo or the editor is read-only. */
	undo(): boolean;
	redo(): boolean;
	canUndo(): boolean;
	canRedo(): boolean;
	/** The body selection in automation positions; null before a document is shown or outside the body. */
	getSelection(): DocxSelectionRange | null;
	/** `view` while read-only for any reason, else `edit`. */
	getMode(): DocxEditorMode;
	/** Sets the host's read-only switch (`view`) or clears it (`edit`); a role lock stays. */
	setMode(mode: DocxEditorMode): void;
	/** The document view: `print`, `draft`, `web`, `read`, `outline` or `focus`. */
	getView(): DocumentView;
	setView(view: DocumentView): boolean;
}

/** Single source of truth for the prop keys every adapter forwards. */
export const EDITOR_PROP_KEYS = [
	'documentModel',
	'readOnly',
	'fileName',
	'reviewAuthor',
	'reviewDisplay',
	'themeColors',
	'locale',
	'theme',
	'showThumbnails',
	'atomicFields',
	'highlightEditableControls',
	'contentLockAllowsFormatting',
	'fieldShading',
	'decorations',
	'readAloud',
	'showToolbar',
	'hiddenActions',
	'ribbonAddIns',
	'collaboration',
	'storage',
	'fileProviders',
	'onlineVideoHosts',
	'onlineVideoSearch',
	'buildingBlocksStore',
	'fieldFileSource',
	'documentSigner',
	'fonts',
	'clockDefaults',
	'limits',
	'customization',
] as const satisfies readonly (keyof EditorProps)[];
export type EditorPropKey = (typeof EDITOR_PROP_KEYS)[number];
// Compile-time guard: adding a key to EditorProps without listing it above is an error.
const propKeysAreComplete: Exclude<keyof EditorProps, EditorPropKey> extends never ? true : never =
	true;
void propKeysAreComplete;

/** Single source of truth for the element events every adapter surfaces. */
export const EDITOR_EVENT_NAMES = [
	'document-change',
	'document-error',
	'document-warning',
	'page-change',
	'dirty-change',
	'readonly-change',
	'file-command',
	'ribbon-action',
	'ribbon-customize',
	'office-ribbon-add-in',
	'collaboration-change',
	'field-select',
	'selection-change',
	'document-load',
	'live-status',
	'zoom-change',
	'mode-change',
] as const satisfies readonly DocxEditorEventName[];
export type EditorEventName = (typeof EDITOR_EVENT_NAMES)[number];

/**
 * Props in forwarding order. `readOnly` and the objects are forwarded only when they change, so a
 * parent that does not sync them never reverts what the user chose inside the editor; customisation
 * precedes the read-only state it can force, and collaboration precedes the document model
 * (forwarded by `mountEditor`), so a document opened in the same update joins the room.
 */
export const EDITOR_CONTRACT: BindingContract<
	DocxEditorElement,
	EditorProps,
	EditorHandle,
	EditorEventName,
	keyof EditorEventOptions,
	WordEditorState
> = {
	state: EDITOR_STATE,
	// `onDirtyChange`, `onModeChange`, `onZoomChange` and `onSelectionChange` are Word's own events
	// under the same names, so the kit does not wire them twice.
	lifecycle: {
		onReady: 'mount',
		onLoad: 'document-load',
		onError: 'document-error',
		onDirtyChange: 'dirty-change',
		onModeChange: 'mode-change',
		onZoomChange: 'zoom-change',
		onSelectionChange: 'selection-change',
	},
	props: {
		locale: { forward: 'always', fallback: 'en' },
		readOnly: { forward: 'changed', fallback: false },
		fileName: { forward: 'defined' },
		reviewAuthor: { forward: 'defined' },
		reviewDisplay: { forward: 'defined' },
		themeColors: {
			forward: 'defined',
			same: shallowEqual,
			apply: (element, value) => (element.themeColors = { ...value }),
		},
		theme: { forward: 'always', fallback: 'auto' },
		showThumbnails: { forward: 'always', fallback: false },
		atomicFields: { forward: 'always', fallback: false },
		highlightEditableControls: { forward: 'always', fallback: false },
		contentLockAllowsFormatting: { forward: 'always', fallback: false },
		fieldShading: { forward: 'always', fallback: 'never' },
		decorations: { forward: 'changed', fallback: [] },
		readAloud: {
			forward: 'changed',
			fallback: null,
			same: shallowEqual,
			apply: (element, value) => (element.readAloud = value ?? null),
		},
		showToolbar: { forward: 'always', fallback: true },
		hiddenActions: {
			forward: 'always',
			apply: (element, value) => {
				if (!sameList(element.hiddenActions, normalizeRibbonActions(value ?? []).ids))
					element.hiddenActions = value ?? [];
			},
		},
		// The element keeps panels whose look is unchanged, so a fresh array per render is cheap.
		ribbonAddIns: {
			forward: 'changed',
			initial: undefined,
			apply: (element, value) => (element.ribbonAddIns = value ?? []),
		},
		customization: { forward: 'changed', fallback: null },
		storage: {
			forward: 'changed',
			fallback: null,
			apply: (element, value) => (element.storage = value ?? undefined),
		},
		fileProviders: {
			forward: 'changed',
			fallback: null,
			apply: (element, value) => (element.fileProviders = value ?? []),
		},
		onlineVideoHosts: {
			forward: 'changed',
			fallback: null,
			apply: (element, value) => (element.onlineVideoHosts = value ?? []),
		},
		onlineVideoSearch: {
			forward: 'changed',
			fallback: null,
			apply: (element, value) => (element.onlineVideoSearch = value ?? undefined),
		},
		buildingBlocksStore: {
			forward: 'changed',
			fallback: null,
			apply: (element, value) => (element.buildingBlocksStore = value ?? undefined),
		},
		fieldFileSource: {
			forward: 'changed',
			fallback: null,
			apply: (element, value) => (element.fieldFileSource = value ?? undefined),
		},
		documentSigner: {
			forward: 'changed',
			fallback: null,
			apply: (element, value) => (element.documentSigner = value ?? undefined),
		},
		// Before the document: faces the host supplies are in the font set when it is laid out.
		fonts: { forward: 'changed', fallback: null, same: sameHostFonts },
		clockDefaults: { forward: 'changed' },
		limits: { forward: 'changed' },
		collaboration: { forward: 'changed', fallback: null, initial: null },
		documentModel: { forward: 'manual' },
	},
	events: {
		'document-change': { option: 'onDocumentChange' },
		'document-error': { option: 'onDocumentError' },
		'document-warning': { option: 'onDocumentWarning', args: eventArgs.detailAndEvent },
		'page-change': { option: 'onPageChange' },
		'dirty-change': { option: 'onDirtyChange' },
		'readonly-change': readOnlyChange,
		// Cancelable: the handler gets the event itself, so a host can call preventDefault().
		'file-command': { option: 'onFileCommand', args: eventArgs.event },
		'ribbon-action': { option: 'onRibbonAction' },
		'ribbon-customize': { option: 'onRibbonCustomize' },
		'office-ribbon-add-in': { option: 'onRibbonAddIn' },
		'collaboration-change': { option: 'onCollaborationChange' },
		'field-select': { option: 'onFieldSelect' },
		'selection-change': { option: 'onSelectionChange' },
		'document-load': { option: 'onDocumentLoad' },
		'live-status': { option: 'onLiveStatus' },
		'zoom-change': { option: 'onZoomChange' },
		'mode-change': { option: 'onModeChange' },
	},
	handle: {
		element: 'get',
		load: 'async',
		save: 'async',
		download: 'async',
		markClean: 'optional-call',
		openCloudFile: 'async',
		setLiveEnabled: 'call',
		dirty: { fallback: false },
		getPage: 'call',
		getPageCount: 'call',
		goToPage: 'call',
		nextPage: 'call',
		previousPage: 'call',
		getZoom: 'call',
		setZoom: 'call',
		zoomIn: 'call',
		zoomOut: 'call',
		undo: 'call',
		redo: 'call',
		canUndo: 'call',
		canRedo: 'call',
		getSelection: 'call',
		getMode: 'call',
		setMode: 'call',
		getView: 'call',
		setView: 'call',
	},
};

/**
 * Handler for one bound event. `file-command` is cancelable, so its handler receives the event
 * itself (its `detail` is the command); every other handler receives the unwrapped detail.
 */
type EditorEventHandler<K extends EditorEventName> = K extends 'file-command'
	? (event: CustomEvent<DocxEditorEventDetail<K>>) => void
	: K extends 'readonly-change'
		? (readOnly: boolean, detail: DocxEditorEventDetail<K>) => void
		: K extends 'document-warning'
			? (message: string, event: CustomEvent<string>) => void
			: (detail: DocxEditorEventDetail<K>) => void;
/** One handler per bound event; a missing key is a compile error in every adapter. */
export type EditorEventHandlers = {
	[K in EditorEventName]: EditorEventHandler<K> | undefined;
};

/** Copies exactly the shared props out of a framework's props/instance object. */
export function pickEditorProps(source: EditorProps): EditorProps {
	return pickProps<EditorProps>(EDITOR_CONTRACT, source);
}
/** Maps per-event handlers (keyed by DOM event name) onto the shared option callbacks. */
export function eventOptions(handlers: EditorEventHandlers): EditorEventOptions {
	return mapEventOptions<EditorEventOptions>(EDITOR_CONTRACT, handlers);
}

/** Options from Svelte's props, whose callbacks are the lower-case options (`ondocumentchange`). */
export function svelteEditorOptions(props: object): EditorOptions {
	return contractOptions<EditorOptions>(EDITOR_CONTRACT, props, svelteHandlerName);
}
/**
 * A handle for adapters that hold a binding which may not be mounted yet: every call reads the
 * current binding and throws a clear error before mount.
 */
export function deferredHandle(current: () => EditorHandle | null | undefined): EditorHandle {
	return kitDeferredHandle(EDITOR_CONTRACT.handle, current);
}

/**
 * The imperative handle every framework exposes (React ref, Vue template ref, Angular component
 * instance, Solid `editorRef`, Svelte component instance). `contract-parity.test.ts` checks each.
 */
export const EDITOR_HANDLE_KEYS = [
	'element',
	'load',
	'save',
	'download',
	'markClean',
	'openCloudFile',
	'setLiveEnabled',
	'dirty',
	'getPage',
	'getPageCount',
	'goToPage',
	'nextPage',
	'previousPage',
	'getZoom',
	'setZoom',
	'zoomIn',
	'zoomOut',
	'undo',
	'redo',
	'canUndo',
	'canRedo',
	'getSelection',
	'getMode',
	'setMode',
	'getView',
	'setView',
] as const satisfies readonly (keyof EditorHandle)[];
export type EditorHandleKey = (typeof EDITOR_HANDLE_KEYS)[number];
// Compile-time guard: adding a member to EditorHandle without listing it above is an error.
const handleKeysAreComplete: Exclude<keyof EditorHandle, EditorHandleKey> extends never
	? true
	: never = true;
void handleKeysAreComplete;
