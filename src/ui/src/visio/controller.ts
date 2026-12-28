import {
	DocumentHistory,
	EMPTY_EDIT_STATE,
	type ViewerEditState,
	type HistoryStep,
	type ReplayedMove,
	type VsdxExportResult,
	snapshotVisioGeometryExpectation,
	assertVisioGeometryExpectation,
	type VisioGeometryExpectation,
} from 'ooxml-core/visio/ui';
import { createWorkerEditor, snapshotEdits, type CancellableEditor } from './worker-editor';
import {
	MAX_INPUT_BYTES,
	editSizeLimit,
	visioCalloutCommand,
	visioContainerCommand,
	visioContainerInsertionEdits,
	visioContainerUpkeep,
	visioWithContainerMembers,
} from 'ooxml-core/visio/ui';
import type { VisioCalloutStyle, VisioContainerStyle } from 'ooxml-core/visio';
import type { LegacyVsdEdit } from 'ooxml-core/visio/load';
import {
	loadVisio,
	createVsdx,
	mergeVisioPages,
	type CreateVsdxOptions,
	deserializeVisioClipboard,
	type VisioDocument,
	type VisioEdit,
	type VisioPackageLimits,
} from 'ooxml-core/visio';
import {
	ViewerClipboardCapture,
	EMPTY_CLIPBOARD_STATE,
	type ViewerClipboardState,
	type ViewerClipboardToken,
	type ClipboardContext,
} from './clipboard-capture';
import { createWorkerClipboardCapture, type CancellableClipboardCapture } from './worker-clipboard';
import {
	ViewerCreationTokens,
	creationCancelled,
	sameCreationContext,
	type CreationContext,
	type ViewerCreationToken,
} from './creation-token';
import {
	EMPTY_SELECTION,
	sameSelection,
	selectionKey,
	snapshotSelection,
	visioSelectByType,
	type VisioSelectByTypeQuery,
	visioDuplicateCommand,
	visioGroupCommand,
	visioUngroupCommand,
	visioSelectionIsOnPage,
	visioPasteCommand,
} from 'ooxml-core/visio/ui';
import {
	EMPTY_LAYER_OVERRIDES,
	documentVisibility,
	survivingOverrides,
	visibleSelection,
	type LayerVisibilityOverride,
} from './viewer-layers';
import {
	assertViewableDocument,
	createTemplateVsdx,
	type VisioTemplateId,
} from 'ooxml-core/visio/ui';
import { assertLoadSize, type CancellableParser } from './worker-parser';
import type { DiagramTool } from './diagram-tool';
import type { ViewerEvents, VisioShapeSelection } from 'ooxml-core/visio/ui';
import {
	EMPTY_TEXT_SEARCH,
	indexDocumentText,
	searchDocumentText,
	validateSearchQuery,
	type DocumentTextIndex,
	type TextSearchState,
} from 'ooxml-core/visio/ui';
import {
	ViewerTextReplacement,
	replacementCancelled,
	sameReplacementContext,
	type ReplacementContext,
	type ViewerTextReplaceToken,
	type ViewerTextReplaceScope,
	type ViewerTextReplacementInput,
} from './replacement-token';
import {
	visioProtectionRefusal,
	visioTextOccurrenceSelection,
	type VisioTextOccurrence,
	type VisioTextReplacePlan,
} from 'ooxml-core/visio/ui';
import type { TextEditCommitter, TextEditOutcome } from './text-edit-outcome';
import { markValidatedDocument } from './render-svg';
import { prepareVisioCharts } from './chart-painter';
import type { PlaceInVersion, ReceivedVersion } from './received-version';

export interface ViewerState {
	/** Host permission, independent of source-format editing support. */
	readonly canEdit: boolean;
	readonly document: VisioDocument | null;
	readonly edit: ViewerEditState;
	readonly pageIndex: number;
	readonly zoom: number;
	readonly loading: boolean;
	readonly error: Error | null;
	readonly search: TextSearchState;
	/** Viewer-only display overrides, independent of saved model and print policy. */
	readonly layerVisibilityOverrides: readonly LayerVisibilityOverride[];
	/** Backward-compatible primary selection, the first entry of selectedShapes. */
	readonly selectedShape: VisioShapeSelection | null;
	readonly selectedShapes: readonly VisioShapeSelection[];
	/** Prepared source selection availability for native clipboard gestures. Payload stays private. */
	readonly clipboard: ViewerClipboardState;
	/** The standalone canvas's active tool; it falls back to the pointer whenever editing stops. */
	readonly tool: DiagramTool;
}
/** Effective mutation availability shared by every diagram UI tool. */
export function canEditDiagram(state: Pick<ViewerState, 'canEdit' | 'edit'>): boolean {
	return state.canEdit !== false && state.edit.sourceAvailable;
}

/** What shows of a drawing with these layers, and what the search finds in it. */
function shownOf(
	document: VisioDocument | null,
	overrides: readonly LayerVisibilityOverride[],
	query: string,
) {
	const visible = documentVisibility(document, overrides);
	const searchIndex = query
		? indexDocumentText(document, (shape) => visible.get(shape) === true)
		: null;
	const search = searchIndex ? searchDocumentText(searchIndex, query) : EMPTY_TEXT_SEARCH;
	return { visible, searchIndex, search };
}
export type ShownOf = typeof shownOf;

export interface SelectionHistory {
	readonly pageId: string;
	readonly beforePageId?: string;
	readonly afterPageId?: string;
	readonly before: readonly VisioShapeSelection[];
	readonly after: readonly VisioShapeSelection[];
	readonly intent: number;
}
interface PostEditSelection {
	readonly pageId: string;
	readonly shapeIds: readonly string[];
	readonly navigate?: boolean;
}
interface ReplacementMutation {
	readonly context: ReplacementContext;
	readonly owner: object;
	readonly next?: VisioTextOccurrence;
	readonly complete: (context: ReplacementContext) => void;
}
type Parser = CancellableParser;
type EventListener = <K extends keyof ViewerEvents>(name: K, detail: ViewerEvents[K]) => void;
/** What differs between the open drawing and a shared package, when only page content does. */
export interface RemoteSourceChange {
	/** Ids of the pages whose content changed. */
	readonly pages: readonly string[];
}
/** Undo and redo of a shared drawing: they act on the local user's edits only. */
export interface SharedHistory {
	undo(): Promise<boolean>;
	redo(): Promise<boolean>;
	canUndo(): boolean;
	canRedo(): boolean;
	/** The identity of a shape among all editors: its id can go to another shape. */
	shapeKey?(pageId: string, shapeId: string): string | undefined;
}
export class ViewerController {
	#sharedHistory: SharedHistory | null = null;
	#state: ViewerState = Object.freeze({
		canEdit: true,
		document: null,
		edit: EMPTY_EDIT_STATE,
		pageIndex: 0,
		zoom: 1,
		loading: false,
		error: null,
		selectedShape: null,
		selectedShapes: EMPTY_SELECTION,
		search: EMPTY_TEXT_SEARCH,
		layerVisibilityOverrides: EMPTY_LAYER_OVERRIDES,
		clipboard: EMPTY_CLIPBOARD_STATE,
		tool: 'pointer',
	});
	#subscribers = new Set<(state: ViewerState) => void>();
	#events = new Set<EventListener>();
	#loadId = 0;
	#destroyed = false;
	#revision = 0;
	#documentGeneration = 0;
	#sourceGeneration = 0;
	#textCommitter: TextEditCommitter | undefined;
	#searchIndex: DocumentTextIndex | null = null;
	#history: DocumentHistory | null = null;
	#undoLevels: number | undefined;
	#selectionHistory = new WeakMap<HistoryStep, SelectionHistory>();
	#selectionIntent = 0;
	#viewIntent = 0;
	#creation = new ViewerCreationTokens(() => this.#creationContext());
	#replacementNavigation = 0;
	#replacementOperation:
		| { owner: object; id: number; source: number; document: number }
		| undefined;
	#replacement = new ViewerTextReplacement({
		context: () => this.#replacementContext(),
		document: () => this.#state.document,
		selection: () => this.#state.selectedShapes,
		navigate: (occurrence, context) => this.#navigateReplacement(occurrence, context),
		mutate: (edits, next, context, owner) => this.#applyReplacement(edits, next, context, owner),
		cancel: (owner) => this.#cancelReplacement(owner),
	});
	#sourceFormat: VisioDocument['format'] | null = null;
	#editId = 0;
	#previewId = 0;
	#previewSink: ((document: VisioDocument | undefined) => void) | undefined;
	#previewEditor: CancellableEditor | undefined;
	#visible = documentVisibility(null);
	#clipboard: ViewerClipboardCapture;
	#clipboardQueued = false;
	#beforeShow: ((document: VisioDocument) => Promise<unknown> | undefined) | undefined;
	#beforeParse: ((bytes: Uint8Array) => void) | undefined;
	constructor(
		private readonly parser: Parser = loadVisio,
		private readonly listenerError: (error: unknown) => void = (error) => {
			if (typeof globalThis.reportError === 'function') globalThis.reportError(error);
			else console.error('Visio viewer listener failed:', error);
		},
		private readonly editor: CancellableEditor = createWorkerEditor(),
		clipboardCapture: CancellableClipboardCapture = createWorkerClipboardCapture(),
	) {
		this.#clipboard = new ViewerClipboardCapture(
			() => this.#clipboardContext(),
			() => this.#history!.current.bytes,
			(clipboard) => {
				if (!this.#destroyed) this.#change({ clipboard });
			},
			clipboardCapture,
		);
	}
	get state(): ViewerState {
		return this.#state;
	}
	/** True once `destroy()` ran; most members then throw. */
	get destroyed(): boolean {
		return this.#destroyed;
	}
	/** Accepted document replacements, including the same object, invalidate captured artifacts. */
	get documentGeneration(): number {
		this.#assertAlive();
		return this.#documentGeneration;
	}
	/** Accepted source/model replacements invalidate drafts; edit/undo/redo keep this source epoch. */
	get sourceGeneration(): number {
		this.#assertAlive();
		return this.#sourceGeneration;
	}
	subscribe(listener: (state: ViewerState) => void): () => void {
		this.#assertAlive();
		this.#subscribers.add(listener);
		if (!this.#notify(() => listener(this.#state))) this.#subscribers.delete(listener);
		return () => this.#subscribers.delete(listener);
	}
	/**
	 * Whether editing is allowed: the host's `canEdit` and `readOnly` switches, a collaboration
	 * `viewer` role and `capabilities.edit` all have to permit it, so none of them can undo another.
	 */
	get canEdit(): boolean {
		return this.#state.canEdit;
	}
	set canEdit(value: boolean) {
		this.#hostCanEdit = Boolean(value);
		this.#applyEditPermission();
	}
	/** The inverse of `canEdit`. True wins over `canEdit`; false only lifts its own restriction. */
	get readOnly(): boolean {
		return !this.#state.canEdit;
	}
	set readOnly(value: boolean) {
		this.#hostReadOnly = Boolean(value);
		this.#applyEditPermission();
	}
	/** Set by sharing while the collaboration role is `viewer`; independent of the host switches. */
	setRoleReadOnly(locked: boolean): void {
		this.#roleReadOnly = locked;
		this.#applyEditPermission();
	}
	/** Set by the `customization` property while `capabilities.edit` is off. */
	setCapabilityReadOnly(locked: boolean): void {
		this.#capabilityReadOnly = locked;
		this.#applyEditPermission();
	}
	/** Set while a drawing opened from a cloud place is read-only (the service or host policy). */
	setFileReadOnly(locked: boolean): void {
		this.#fileReadOnly = locked;
		this.#applyEditPermission();
	}
	get fileReadOnly(): boolean {
		return this.#fileReadOnly;
	}
	#fileReadOnly = false;
	#hostCanEdit = true;
	#hostReadOnly = false;
	#roleReadOnly = false;
	#capabilityReadOnly = false;
	/** Set while the drawing is too large to edit here (its read says so). */
	#sizeReadOnly = false;
	#editPermitted(): boolean {
		return (
			this.#hostCanEdit &&
			!this.#hostReadOnly &&
			!this.#roleReadOnly &&
			!this.#capabilityReadOnly &&
			!this.#fileReadOnly &&
			!this.#sizeReadOnly
		);
	}
	#applyEditPermission(): void {
		this.#assertAlive();
		const value = this.#editPermitted();
		if (value === this.#state.canEdit) return;
		if (!value) {
			this.cancelEdit();
			this.cancelPreview();
		}
		this.#change({ canEdit: value });
	}
	/** Pick the canvas tool. A drawing tool needs edit permission and a source-backed drawing. */
	setTool(tool: DiagramTool): void {
		this.#assertAlive();
		if (tool === this.#state.tool) return;
		if (tool !== 'pointer' && !canEditDiagram(this.#state)) return;
		this.#change({ tool });
	}
	onEvent(listener: EventListener): () => void {
		this.#assertAlive();
		this.#events.add(listener);
		return () => this.#events.delete(listener);
	}
	/**
	 * Run `hook` between parsing a drawing and showing it, while `loading` is still true (the
	 * viewer waits there, bounded, for the webfonts the drawing draws). A hook that returns
	 * nothing adds no wait; one that rejects is ignored. A newer load or `cancelLoad` wins.
	 */
	setBeforeShow(
		hook: ((document: VisioDocument) => Promise<unknown> | undefined) | undefined,
	): void {
		this.#beforeShow = hook;
	}
	/**
	 * Run `hook` with a file's bytes just before they are parsed (the viewer starts the drawing's
	 * webfonts there, so they download during the parse). It must not keep the bytes; one that
	 * throws is ignored.
	 */
	setBeforeParse(hook: ((bytes: Uint8Array) => void) | undefined): void {
		this.#beforeParse = hook;
	}
	setDocument(document: VisioDocument | null): void {
		this.#assertAlive();
		if (document) assertViewableDocument(document);
		// Its charts draw as frames until the chart painter loads; the viewer then draws them.
		if (document) void prepareVisioCharts(document)?.catch(() => undefined);
		const visible = documentVisibility(document);
		++this.#documentGeneration;
		++this.#sourceGeneration;
		this.#invalidateEdit();
		this.#history = null;
		this.#selectionHistory = new WeakMap();
		this.#sourceFormat = null;
		this.#loadId++;
		this.parser.cancel?.();
		this.#searchIndex = null;
		this.#visible = visible;
		this.#change({
			document,
			edit: EMPTY_EDIT_STATE,
			pageIndex: 0,
			loading: false,
			error: null,
			selectedShape: null,
			search: EMPTY_TEXT_SEARCH,
			layerVisibilityOverrides: EMPTY_LAYER_OVERRIDES,
		});
	}
	setPage(index: number): void {
		this.#assertAlive();
		const count = this.#state.document?.pages.length ?? 0;
		const next = Math.max(0, Math.min(count - 1, Number.isFinite(index) ? Math.trunc(index) : 0));
		if (next === this.#state.pageIndex) return;
		++this.#selectionIntent;
		if (this.#change({ pageIndex: next, selectedShape: null, search: this.#inactiveSearch() }))
			this.#emit('page-change', next);
	}
	setZoom(zoom: number): void {
		this.#assertAlive();
		const next = Math.max(0.1, Math.min(8, Number.isFinite(zoom) ? zoom : 1));
		if (next === this.#state.zoom) return;
		if (this.#change({ zoom: next })) this.#emit('zoom-change', next);
	}
	selectShape(shape: ViewerState['selectedShape']): void {
		this.#assertAlive();
		const revision = this.#revision;
		if (
			shape &&
			!visibleSelection(this.#state.document, this.#state.pageIndex, shape, this.#visible)
		)
			return;
		if (this.#destroyed || revision !== this.#revision) return;
		this.selectShapes(shape ? [shape] : EMPTY_SELECTION);
	}
	/** Replace the ordered selection; hidden/missing targets and group descendants are omitted. */
	selectShapes(shapes: readonly VisioShapeSelection[]): void {
		this.#assertAlive();
		const revision = this.#revision;
		const selectedShapes = snapshotSelection(
			this.#state.document,
			this.#state.pageIndex,
			shapes,
			this.#visible,
		);
		// Host getters may replace the document or issue newer selection while being snapshotted.
		if (this.#destroyed || revision !== this.#revision) return;
		++this.#selectionIntent;
		if (this.#change({ selectedShapes, search: this.#inactiveSearch() }))
			this.#emit('shape-select', this.#state.selectedShape);
	}
	toggleShapeSelection(shape: VisioShapeSelection): void {
		this.#assertAlive();
		const revision = this.#revision;
		const pageId = this.#state.document?.pages[this.#state.pageIndex]?.id ?? '';
		const key = selectionKey(shape, pageId);
		if (this.#destroyed || revision !== this.#revision) return;
		const current = this.#state.selectedShapes;
		const found = current.some((item) => selectionKey(item, pageId) === key);
		this.selectShapes(
			found ? current.filter((item) => selectionKey(item, pageId) !== key) : [...current, shape],
		);
	}
	/** Select the current page's visible top-level shapes, excluding background-page content. */
	selectAll(): void {
		this.#assertAlive();
		const page = this.#state.document?.pages[this.#state.pageIndex];
		this.selectShapes(
			page?.shapes
				.filter((shape) => this.#visible.get(shape) !== false)
				.map((shape) => ({ id: shape.id, name: shape.name, pageId: page.id })) ?? EMPTY_SELECTION,
		);
	}
	/** Select the current page's visible top-level shapes of a type, on a layer or of a master. */
	selectByType(query: VisioSelectByTypeQuery): void {
		this.#assertAlive();
		const page = this.#state.document?.pages[this.#state.pageIndex];
		if (page)
			this.selectShapes(
				visioSelectByType(page, query, (shape) => this.#visible.get(shape) !== false),
			);
	}
	clearSelection(): void {
		this.selectShapes(EMPTY_SELECTION);
	}
	/** Override one source-page layer for viewing. null restores its saved display flag. */
	setLayerVisibility(pageId: string, layerId: string, visible: boolean | null): void {
		this.#assertAlive();
		const page = this.#state.document?.pages.find((candidate) => candidate.id === pageId);
		if (!page) throw new Error('The layer override page does not belong to this document.');
		if (!page.layers?.some((layer) => layer.id === layerId))
			throw new Error('The layer does not belong to this page.');
		if (visible !== null && typeof visible !== 'boolean')
			throw new Error('Layer visibility must be boolean or null.');
		const previous = this.#state.layerVisibilityOverrides;
		const found = previous.find((entry) => entry.pageId === pageId && entry.layerId === layerId);
		if (visible === null ? !found : found?.visible === visible) return;
		const next = previous.filter((entry) => entry !== found);
		if (visible !== null) next.push(Object.freeze({ pageId, layerId, visible }));
		this.#setLayerOverrides(Object.freeze(next));
	}
	/** Reset a source page, or all pages when omitted. Does not modify the document. */
	resetLayerVisibility(pageId?: string): void {
		this.#assertAlive();
		if (pageId !== undefined && !this.#state.document?.pages.some((page) => page.id === pageId))
			throw new Error('The layer override page does not belong to this document.');
		const previous = this.#state.layerVisibilityOverrides;
		const next =
			pageId === undefined
				? EMPTY_LAYER_OVERRIDES
				: Object.freeze(previous.filter((entry) => entry.pageId !== pageId));
		if (next.length !== previous.length) this.#setLayerOverrides(next);
	}
	#setLayerOverrides(layerVisibilityOverrides: readonly LayerVisibilityOverride[]): void {
		const { visible, searchIndex, search } = shownOf(
			this.#state.document,
			layerVisibilityOverrides,
			this.#state.search.query,
		);
		const selectedShapes = snapshotSelection(
			this.#state.document,
			this.#state.pageIndex,
			this.#state.selectedShapes,
			visible,
		);
		const changedSelection = !sameSelection(selectedShapes, this.#state.selectedShapes);
		if (changedSelection) ++this.#selectionIntent;
		this.#visible = visible;
		this.#searchIndex = searchIndex;
		if (
			this.#change({
				layerVisibilityOverrides,
				search,
				selectedShapes,
			}) &&
			changedSelection
		)
			this.#emit('shape-select', this.#state.selectedShape);
	}
	/** Search does not change the page or selection until explicit result navigation. */
	setSearchQuery(query: string): void {
		this.#assertAlive();
		validateSearchQuery(query);
		if (query === this.#state.search.query) return;
		this.#searchIndex ??= indexDocumentText(
			this.#state.document,
			(shape) => this.#visible.get(shape) === true,
		);
		this.#change({ search: searchDocumentText(this.#searchIndex, query) });
	}
	selectSearchResult(index: number): void {
		this.#assertAlive();
		if (!Number.isSafeInteger(index)) return;
		const result = this.#state.search.results[index];
		if (!result) return;
		const pageChanged = this.#state.pageIndex !== result.pageIndex;
		if (
			!this.#change({
				search: Object.freeze({ ...this.#state.search, activeIndex: index }),
				pageIndex: result.pageIndex,
				...(pageChanged ? { selectedShape: null } : {}),
			})
		)
			return;
		const revision = this.#revision;
		if (pageChanged) this.#emit('page-change', result.pageIndex);
		// Page callbacks/subscribers may replace the document or issue newer navigation.
		if (this.#destroyed || revision !== this.#revision) return;
		const shape = { id: result.shapeId, name: result.shapeName, pageId: result.pageId };
		++this.#selectionIntent;
		if (this.#change({ selectedShape: shape })) this.#emit('shape-select', shape);
	}
	nextSearchResult(): void {
		this.#assertAlive();
		const { activeIndex, results } = this.#state.search;
		if (results.length) this.selectSearchResult((activeIndex + 1) % results.length);
	}
	previousSearchResult(): void {
		this.#assertAlive();
		const { activeIndex, results } = this.#state.search;
		if (results.length)
			this.selectSearchResult(activeIndex <= 0 ? results.length - 1 : activeIndex - 1);
	}
	#inactiveSearch(): TextSearchState {
		return this.#state.search.activeIndex < 0
			? this.#state.search
			: Object.freeze({ ...this.#state.search, activeIndex: -1 });
	}
	/** Package limits for subsequently opened drawings. */
	limits: Partial<VisioPackageLimits> | undefined;

	async load(bytes: Uint8Array | ArrayBuffer): Promise<void> {
		this.#assertAlive();
		assertLoadSize(bytes.byteLength, this.limits);
		const owned =
			bytes instanceof Uint8Array ? Uint8Array.from(bytes) : new Uint8Array(bytes.slice(0));
		return this.loadSource(() => owned);
	}
	/** A fresh source-backed drawing shares load replacement and cancellation behavior. */
	async createBlankDrawing(options?: CreateVsdxOptions): Promise<void> {
		return this.loadSource(() => createVsdx(options));
	}
	/** A starter drawing from File > New shares the blank drawing's load path. */
	async createFromTemplate(template: VisioTemplateId): Promise<void> {
		return this.loadSource(() => createTemplateVsdx(template));
	}
	/** Reading bytes shares the same request epoch and error state as parsing them. */
	async loadSource(
		read: () => Uint8Array | ArrayBuffer | Promise<Uint8Array | ArrayBuffer>,
	): Promise<void> {
		this.#assertAlive();
		const id = ++this.#loadId;
		const limits = this.limits && { ...this.limits };
		this.#invalidateEdit();
		this.parser.cancel?.();
		this.#change({ loading: true, error: null, edit: this.#sourceEditState() });
		if (this.#destroyed || id !== this.#loadId) return;
		let document: VisioDocument;
		let history: DocumentHistory;
		let visible: ReturnType<typeof documentVisibility>;
		try {
			const bytes = await read();
			if (this.#destroyed || id !== this.#loadId) return;
			assertLoadSize(bytes.byteLength, limits);
			const owned =
				bytes instanceof Uint8Array ? Uint8Array.from(bytes) : new Uint8Array(bytes.slice(0));
			try {
				// The host starts work that can overlap the parse (the drawing's webfonts).
				this.#beforeParse?.(owned);
			} catch {
				// A failing hook never blocks the load.
			}
			const input = Uint8Array.from(owned);
			document = await (limits ? this.parser(input, { limits }) : this.parser(input));
			if (this.#destroyed || id !== this.#loadId) return;
			assertViewableDocument(document);
			markValidatedDocument(document);
			// Retain original source bytes privately, including preview-only VSD and VDX.
			history = new DocumentHistory(
				owned,
				this.#undoLevels === undefined ? undefined : this.#undoLevels + 1,
			);
			visible = documentVisibility(document);
		} catch (cause) {
			if (this.#destroyed || id !== this.#loadId) return;
			const error = cause instanceof Error ? cause : new Error(String(cause));
			this.#change({ loading: false, error });
			if (!this.#destroyed && id === this.#loadId) this.#emit('document-error', error);
			throw error;
		}
		// A drawing with a chart loads the chart painter before it shows, so the chart draws at once
		// (one that cannot load leaves the chart's frame).
		const charts = prepareVisioCharts(document)?.catch(() => undefined);
		const ready = this.#beforeShow?.(document);
		if (ready || charts) {
			await Promise.all([ready?.catch(() => undefined), charts]);
			if (this.#destroyed || id !== this.#loadId) return;
		}
		this.#history = history;
		this.#selectionHistory = new WeakMap();
		this.#sourceFormat = document.format;
		this.#searchIndex = null;
		this.#visible = visible;
		++this.#documentGeneration;
		++this.#sourceGeneration;
		this.#change({
			document,
			edit: document.format === 'vsdx' ? history.state : EMPTY_EDIT_STATE,
			pageIndex: 0,
			loading: false,
			error: null,
			selectedShape: null,
			selectedShapes: EMPTY_SELECTION,
			search: EMPTY_TEXT_SEARCH,
			layerVisibilityOverrides: EMPTY_LAYER_OVERRIDES,
		});
		if (!this.#destroyed && id === this.#loadId) this.#emit('document-load', document);
	}
	cancelLoad(): void {
		this.#assertAlive();
		++this.#loadId;
		this.parser.cancel?.();
		this.#invalidateEdit();
		this.#change({ loading: false, edit: this.#sourceEditState() });
	}
	destroy(): void {
		if (this.#destroyed) return;
		this.#destroyed = true;
		this.#clipboard.destroy();
		this.cancelPreview();
		this.#invalidateEdit();
		this.#history = null;
		this.#selectionHistory = new WeakMap();
		this.#sourceFormat = null;
		++this.#documentGeneration;
		++this.#sourceGeneration;
		++this.#loadId;
		this.parser.cancel?.();
		this.parser.dispose?.();
		this.#subscribers.clear();
		this.#events.clear();
		this.#searchIndex = null;
		this.#visible = documentVisibility(null);
		this.#state = Object.freeze({
			canEdit: this.#state.canEdit,
			document: null,
			edit: EMPTY_EDIT_STATE,
			pageIndex: 0,
			zoom: 1,
			loading: false,
			error: null,
			selectedShape: null,
			selectedShapes: EMPTY_SELECTION,
			search: EMPTY_TEXT_SEARCH,
			layerVisibilityOverrides: EMPTY_LAYER_OVERRIDES,
			clipboard: EMPTY_CLIPBOARD_STATE,
			tool: 'pointer',
		});
	}
	/** Replace one source-backed local plain-text target. Core decides target support. */
	async replacePlainText(
		pageId: string,
		shapeId: string,
		text: string,
		mayCommit?: () => boolean,
	): Promise<void> {
		const command = { type: 'replace-plain-text' as const, pageId, shapeId, text };
		return this.applyEdits([command], mayCommit);
	}
	/** Atomic source-backed edits. Core owns protection, dependency and target validation. */
	async applyEdits(edits: readonly VisioEdit[], mayCommit?: () => boolean): Promise<void> {
		if (!this.canEdit) throw new Error('The drawing is read-only.');
		if (mayCommit) return this.#mutate({ kind: 'edit', mayCommit }, snapshotEdits(edits));
		const preview = this.#previewSink;
		if (!preview) return this.#mutate('edit', snapshotEdits(edits));
		// A preview of an edit the editor would refuse is no preview, not an error.
		let commands: VisioEdit[];
		try {
			commands = snapshotEdits(edits);
		} catch {
			return preview(undefined);
		}
		return this.#preview(commands, preview);
	}
	/** The mounted canvas registers how its inline text draft is committed; see `commitTextEdit`. */
	registerTextCommitter(committer: TextEditCommitter): () => void {
		this.#textCommitter = committer;
		return () => {
			if (this.#textCommitter === committer) this.#textCommitter = undefined;
		};
	}
	/**
	 * Commit the text being typed into a shape on the mounted canvas, so a host Save sees it. Resolves
	 * after the edit completed (also one already being committed) with a typed outcome; with no draft
	 * or no canvas it is `unchanged`. A draft of another document is never applied.
	 */
	async commitTextEdit(): Promise<TextEditOutcome> {
		if (this.#destroyed)
			return {
				status: 'cancelled',
				reason: 'destroyed',
				sourceGeneration: this.#sourceGeneration,
				documentGeneration: this.#documentGeneration,
			};
		const committer = this.#textCommitter;
		if (committer) return committer();
		return {
			status: 'unchanged',
			reason: 'no-draft',
			sourceGeneration: this.#sourceGeneration,
			documentGeneration: this.#documentGeneration,
		};
	}
	/** True while `previewing` runs, so a caller that wraps edits can skip its own follow-up work. */
	get isPreviewing(): boolean {
		return this.#previewSink !== undefined;
	}
	/**
	 * Run `apply`, which asks for edits as usual (a gallery's pick handler, say), and hand the
	 * drawing those edits would produce to `sink` instead of committing them: history, the saved
	 * state and the selection are untouched. `sink` gets `undefined` when the edit is refused or
	 * the drawing changed first. Edits are worked out on their own editor, so a preview never
	 * cancels a real edit and a real edit never waits on one.
	 */
	previewing(sink: (document: VisioDocument | undefined) => void, apply: () => void): void {
		this.#previewSink = sink;
		try {
			apply();
		} finally {
			this.#previewSink = undefined;
		}
	}
	/** Drop any preview in flight: its result will be ignored and its worker stopped. */
	cancelPreview(): void {
		++this.#previewId;
		this.#previewEditor?.cancel?.();
	}
	async #preview(
		commands: VisioEdit[],
		sink: (document: VisioDocument | undefined) => void,
	): Promise<void> {
		const history = this.#history;
		const snapshot = history?.current;
		const loadId = this.#loadId;
		const id = ++this.#previewId;
		const state = this.#state;
		if (
			!history ||
			this.#destroyed ||
			state.loading ||
			state.edit.busy ||
			state.document?.format !== 'vsdx' ||
			visioProtectionRefusal(state.document, commands)
		)
			return sink(undefined);
		// Its own worker editor (so a preview never cancels a real edit), with the same host fonts.
		this.#previewEditor ??=
			this.editor.fork?.() ??
			(typeof this.editor.cancel === 'function' ? createWorkerEditor() : this.editor);
		let document: VisioDocument | undefined;
		try {
			const result = await this.#previewEditor(Uint8Array.from(snapshot!.bytes), commands);
			document = result.document;
		} catch {
			document = undefined;
		}
		// A newer preview, a real edit or a reload since the request makes this one stale.
		const stale =
			id !== this.#previewId ||
			this.#destroyed ||
			history !== this.#history ||
			history.current !== snapshot ||
			loadId !== this.#loadId ||
			this.#state.edit.busy;
		sink(stale ? undefined : document);
	}
	captureTextReplaceToken(scope: ViewerTextReplaceScope): ViewerTextReplaceToken {
		this.#assertAlive();
		return this.#replacement.capture(scope);
	}
	isTextReplaceTokenCurrent(token: ViewerTextReplaceToken): boolean {
		return this.#replacement.current(token);
	}
	/** Cancel only the pending application owned by this replacement token. */
	cancelTextReplace(token: ViewerTextReplaceToken): void {
		this.#replacement.cancel(token);
	}
	getTextReplaceOccurrences(token: ViewerTextReplaceToken, query: string) {
		return this.#replacement.occurrences(token, query);
	}
	planTextReplacement(token: ViewerTextReplaceToken, input: ViewerTextReplacementInput) {
		return this.#replacement.plan(token, input);
	}
	selectTextReplaceOccurrence(
		token: ViewerTextReplaceToken,
		occurrence: VisioTextOccurrence,
		query: string,
	): ViewerTextReplaceToken {
		return this.#replacement.navigate(token, occurrence, query);
	}
	applyTextReplacePlan(
		plan: VisioTextReplacePlan,
		token: ViewerTextReplaceToken,
	): Promise<ViewerTextReplaceToken> {
		return this.#replacement.apply(plan, token);
	}
	/** Gesture batches may only edit the captured current-page selection. */
	async applySelectionEdits(
		edits: readonly VisioEdit[],
		expected?: VisioGeometryExpectation,
	): Promise<void> {
		const preview = this.#previewSink;
		try {
			return await this.#applySelectionEdits(edits, preview, expected);
		} catch (error) {
			if (!preview) throw error;
			preview(undefined);
		}
	}
	async #applySelectionEdits(
		edits: readonly VisioEdit[],
		preview: ((document: VisioDocument | undefined) => void) | undefined,
		expected?: VisioGeometryExpectation,
	): Promise<void> {
		this.#assertAlive();
		const revision = this.#revision;
		const state = this.#state;
		const page = state.document?.pages[state.pageIndex];
		const pageId = page?.id;
		const ids = state.selectedShapes.map((shape) => shape.id);
		// Members of a selected container move with it, as in Visio.
		const selected = new Set(page ? visioWithContainerMembers(page, ids) : ids);
		const commands = snapshotEdits(edits);
		const geometry = expected && snapshotVisioGeometryExpectation(expected);
		if (this.#destroyed || revision !== this.#revision)
			throw new DOMException('The selection edit was superseded or cancelled.', 'AbortError');
		if (
			!pageId ||
			!selected.size ||
			!commands.length ||
			!state.selectedShapes.every((shape) => visioSelectionIsOnPage(shape, pageId)) ||
			(geometry &&
				(geometry.pageId !== pageId ||
					geometry.members.some((member) => !selected.has(member.id)))) ||
			commands.some(
				(command) =>
					!('shapeId' in command) || command.pageId !== pageId || !selected.has(command.shapeId),
			)
		)
			throw new Error('Selection edits must target selected shapes on the current page.');
		const upkeep = !preview && page ? visioContainerUpkeep(page, commands) : undefined;
		if (preview)
			return this.#preview(commands, (document) => {
				try {
					if (document && geometry) assertVisioGeometryExpectation(document, geometry);
				} catch {
					return preview(undefined);
				}
				preview(document);
			});
		return this.#mutate(
			'edit',
			[...commands, ...(upkeep ? [upkeep] : [])],
			undefined,
			undefined,
			true,
			undefined,
			undefined,
			undefined,
			geometry,
		);
	}
	/** Capture an internal drawing intent before pointer movement or draft input. */
	captureCreationToken(pageId: string): ViewerCreationToken {
		this.#assertAlive();
		return this.#creation.capture(pageId);
	}
	isCreationTokenCurrent(token: ViewerCreationToken): boolean {
		return this.#creation.current(token);
	}
	/** Internal drawing adapter entry point: creation and its selection form one history edge. */
	async applyCreationEdits(edits: readonly VisioEdit[], token: ViewerCreationToken): Promise<void> {
		this.#assertAlive();
		const context = this.#creation.require(token);
		const revision = this.#revision;
		const commands = snapshotEdits(edits);
		if (this.#destroyed || revision !== this.#revision) throw creationCancelled();
		this.#creation.require(token);
		const creates = commands.filter((command) =>
			[
				'create-rectangle',
				'create-ellipse',
				'create-line',
				'create-text-box',
				'create-path',
				'insert-picture',
				'insert-chart-object',
				'insert-document-object',
				'insert-master-instance',
				'drop-stencil-master',
			].includes(command.type),
		);
		const created = new Set(
			creates.map((command) => ('shapeId' in command ? command.shapeId : '')),
		);
		if (
			!creates.length ||
			commands.some(
				(command) =>
					!('pageId' in command) ||
					command.pageId !== context.pageId ||
					!('shapeId' in command) ||
					// Besides creations, only the new shapes' own formatting (a stencil's style) rides along.
					(!creates.includes(command) &&
						(command.type !== 'format-shape' || !created.has(command.shapeId))),
			)
		)
			throw new Error('Creation edits must create shapes on the captured current page.');
		const shapeIds = Object.freeze([...created]);
		const createPage = this.#state.document?.pages.find((item) => item.id === context.pageId);
		const createUpkeep = createPage ? visioContainerUpkeep(createPage, commands) : undefined;
		return this.#mutate(
			'edit',
			[...commands, ...(createUpkeep ? [createUpkeep] : [])],
			undefined,
			{ pageId: context.pageId, shapeIds },
			true,
			context,
		);
	}
	/** Duplicate the current page selection as one source edit and selection history transition. */
	async duplicateSelection(): Promise<void> {
		this.#assertAlive();
		const revision = this.#revision;
		const page = this.#state.document?.pages[this.#state.pageIndex];
		const selected = this.#state.selectedShapes;
		if (
			!page ||
			!selected.length ||
			!selected.every((shape) => visioSelectionIsOnPage(shape, page.id))
		)
			throw new Error('Select shapes on the current page before duplicating.');
		const command = visioDuplicateCommand(
			page,
			selected.map((shape) => shape.id),
		);
		if (this.#destroyed || revision !== this.#revision)
			throw new DOMException('The diagram selection was superseded.', 'AbortError');
		if (!command) throw new Error('The selected shapes cannot be duplicated safely.');
		return this.#mutate('edit', snapshotEdits([command]), undefined, {
			pageId: command.pageId,
			shapeIds: Object.freeze(command.copies.map((copy) => copy.newShapeId)),
		});
	}
	/** Group the selection, or ungroup one selected group, as one edit and selection transition. */
	async groupSelection(operation: 'group' | 'ungroup'): Promise<void> {
		this.#assertAlive();
		const page = this.#state.document?.pages[this.#state.pageIndex];
		const selected = this.#state.selectedShapes;
		if (!page || !selected.every((shape) => visioSelectionIsOnPage(shape, page.id)))
			throw new Error('Select shapes on the current page before grouping.');
		const ids = selected.map((shape) => shape.id);
		const command =
			operation === 'group' ? visioGroupCommand(page, ids) : visioUngroupCommand(page, ids);
		if (!command)
			throw new Error(
				operation === 'group'
					? 'Select two or more local, unglued top-level shapes to group.'
					: 'Select one local, unglued group to ungroup.',
			);
		const shapeIds =
			command.type === 'group-shapes'
				? [command.shapeId]
				: page.shapes.find((shape) => shape.id === command.shapeId)!.children.map((s) => s.id);
		return this.#mutate('edit', snapshotEdits([command]), undefined, {
			pageId: page.id,
			shapeIds: Object.freeze(shapeIds),
		});
	}
	/** Insert > Container or Callout for the selection as one edit; the new part is selected. */
	async insertDiagramPart(
		part:
			| { kind: 'container'; style: VisioContainerStyle; heading?: string }
			| { kind: 'callout'; style: VisioCalloutStyle },
	): Promise<void> {
		this.#assertAlive();
		const page = this.#state.document?.pages[this.#state.pageIndex];
		const selected = this.#state.selectedShapes;
		if (!page || !selected.every((shape) => visioSelectionIsOnPage(shape, page.id)))
			throw new Error('Select shapes on the current page first.');
		const ids = selected.map((shape) => shape.id);
		const command =
			part.kind === 'container'
				? visioContainerCommand(page, ids, part.style, part.heading)
				: visioCalloutCommand(page, ids, part.style);
		if (!command)
			throw new Error(
				part.kind === 'container'
					? 'Select top-level shapes on this page to contain.'
					: 'Select one two-dimensional shape for the callout.',
			);
		const edits =
			command.type === 'insert-container' ? visioContainerInsertionEdits(page, command) : [command];
		return this.#mutate('edit', snapshotEdits(edits), undefined, {
			pageId: page.id,
			shapeIds: Object.freeze([command.shapeId]),
		});
	}
	captureClipboardToken(): ViewerClipboardToken {
		this.#assertAlive();
		return this.#clipboard.token();
	}
	getPreparedClipboard(token: ViewerClipboardToken): string | null {
		this.#assertAlive();
		return this.#clipboard.prepared(token);
	}
	async prepareClipboardSelection(token: ViewerClipboardToken): Promise<string> {
		this.#assertAlive();
		return this.#clipboard.prepare(token);
	}
	/** Called only after the DOM transport has successfully written the captured payload. */
	async cutPreparedSelection(token: ViewerClipboardToken): Promise<void> {
		this.#assertAlive();
		const context = this.#clipboard.require(token);
		if (!this.#clipboard.prepared(token))
			throw new Error('Prepare the selected shapes before cutting.');
		return this.#mutate(
			'edit',
			snapshotEdits(
				context.shapeIds.map((shapeId) => ({
					type: 'delete-shape',
					pageId: context.pageId,
					shapeId,
				})),
			),
			undefined,
			undefined,
			true,
		);
	}
	/** The supplied text must come from the current clipboard read, never an internal fallback. */
	async pasteClipboardText(text: string, token: ViewerClipboardToken): Promise<void> {
		this.#assertAlive();
		const context = this.#clipboard.require(token);
		const clipboard = deserializeVisioClipboard(text);
		const page = this.#state.document!.pages[this.#state.pageIndex]!;
		const command = visioPasteCommand(page, clipboard);
		this.#clipboard.require(token);
		if (!command) throw new Error('The clipboard shapes cannot be pasted on this page safely.');
		return this.#mutate(
			'edit',
			snapshotEdits([command]),
			undefined,
			{
				pageId: context.pageId,
				shapeIds: Object.freeze(command.copies.map((copy) => copy.newShapeId)),
			},
			true,
		);
	}
	#clipboardContext(): ClipboardContext | undefined {
		if (
			this.#destroyed ||
			!this.#history ||
			this.#sourceFormat !== 'vsdx' ||
			this.#state.document?.format !== 'vsdx' ||
			this.#state.loading ||
			this.#state.edit.busy
		)
			return undefined;
		const revision = this.#revision;
		try {
			const pageId = this.#state.document.pages[this.#state.pageIndex]?.id;
			const selected = this.#state.selectedShapes;
			if (
				!pageId ||
				!selected.every((shape) => visioSelectionIsOnPage(shape, pageId)) ||
				this.#destroyed ||
				revision !== this.#revision
			)
				return undefined;
			return Object.freeze({
				sourceGeneration: this.#sourceGeneration,
				documentGeneration: this.#documentGeneration,
				operationGeneration: this.#editId,
				selectionIntent: this.#selectionIntent,
				pageId,
				selectionCount: selected.length,
				shapeIds:
					selected.length <= 1000
						? Object.freeze(selected.map((shape) => shape.id))
						: Object.freeze([]),
			});
		} catch {
			return undefined;
		}
	}
	/** Number of undo steps kept (File > Options > Advanced); applies to the open drawing at once. */
	get undoLevels(): number | undefined {
		return this.#undoLevels;
	}
	set undoLevels(levels: number | undefined) {
		this.#undoLevels = levels;
		if (!this.#history || levels === undefined) return;
		this.#history.maxEntries = levels + 1;
		this.#change({ edit: this.#sourceEditState() });
	}
	/**
	 * While set (a shared drawing), undo and redo go to `history` instead of the package history,
	 * and the edit state reports its stacks. Pass null to restore the package history.
	 */
	setSharedHistory(history: SharedHistory | null): void {
		this.#assertAlive();
		this.#sharedHistory = history;
		this.refreshHistory();
	}
	/** What tells a shape of a shared drawing from another one that takes over its id. */
	shapeKey(pageId: string, shapeId: string): string | undefined {
		return this.#sharedHistory?.shapeKey?.(pageId, shapeId);
	}
	/** Changes with every drawing that is opened, not with its edits. */
	get loadGeneration(): number {
		return this.#loadId;
	}
	/** Re-reads the undo and redo availability of a shared history. */
	refreshHistory(): void {
		if (!this.#destroyed) this.#change({ edit: this.#sourceEditState() });
	}
	async undo(): Promise<void> {
		if (this.#sharedHistory) {
			this.#assertAlive();
			if (!this.canEdit) throw new Error('The drawing is read-only.');
			await this.#sharedHistory.undo();
			return;
		}
		return this.#mutate('undo');
	}
	/**
	 * Adopt a package from a shared session as one undoable history step. Emits `document-change`
	 * with kind `remote`, which a session must not publish back.
	 */
	async applyRemoteSource(bytes: Uint8Array, change?: RemoteSourceChange): Promise<void> {
		return this.#mutate('remote', undefined, bytes, undefined, false, undefined, undefined, change);
	}

	/** Adopt an AutoRecover snapshot only while the document is still editable and clean. */
	async restoreRecovery(bytes: Uint8Array, current: () => boolean): Promise<void> {
		return this.#mutate({ kind: 'remote', mayCommit: current }, undefined, bytes);
	}

	/**
	 * Shows an edited copy of the drawing as one undoable edit of it: the page, layers and zoom
	 * stay, and a shared room gets it as it gets any edit. `current` is asked once more just before.
	 * With `fresh` it cannot be undone and the history starts there.
	 */
	async replaceSource(bytes: Uint8Array, current: () => boolean, fresh = false): Promise<void> {
		if (!this.canEdit) throw new Error('The drawing is read-only.');
		const operation = { kind: 'remote' as const, mayCommit: current, local: true, fresh };
		return this.#mutate(operation, undefined, bytes);
	}
	/**
	 * Reads a shared package. With `change` (only the content of these pages differs from the open
	 * drawing) and a parser that can read pages, just those pages are read and spliced into the
	 * open document; anything else, or a merge that cannot match a whole read, reads the whole
	 * package. The drawing it returns has been checked (`assertViewableDocument`).
	 */
	async #parseRemote(
		bytes: Uint8Array,
		change: RemoteSourceChange | undefined,
		parser: Parser = this.parser,
	): Promise<VisioDocument> {
		const previous = this.#state.document;
		const pages = parser.pages;
		if (change && pages && previous?.format === 'vsdx') {
			try {
				const partial = await pages(Uint8Array.from(bytes), change.pages);
				const merged = mergeVisioPages(previous, partial, change.pages);
				if (merged) {
					// Each page read alone has the limits of a whole drawing, so together they may pass
					// them. A whole read leaves something out then.
					assertViewableDocument(merged);
					return merged;
				}
			} catch (cause) {
				// A cancelled read stays cancelled; any other failure is retried on the whole package.
				if (cause instanceof DOMException && cause.name === 'AbortError') throw cause;
			}
		}
		const document = await parser(Uint8Array.from(bytes));
		assertViewableDocument(document);
		return document;
	}
	#renames: PlaceInVersion | undefined;
	/** While a version with the changes of others is shown: where a page or shape is in it. */
	get renames(): PlaceInVersion | undefined {
		return this.#renames;
	}
	/**
	 * Shows a version with the changes of others in place of the open drawing, also a read-only one.
	 * The page, zoom, layers and selection stay, and so do the undo steps, which take back the
	 * user's own changes only. Editing goes on while it is read: an edit made meanwhile, or
	 * `mayShow`, stops it with an `AbortError` and the drawing as it was. Emits `document-change`
	 * with kind `remote`.
	 */
	async showVersion(version: ReceivedVersion): Promise<void> {
		const history = this.#history;
		const generation = this.#documentGeneration;
		const loadId = this.#loadId;
		const assertCurrent = () => {
			if (
				this.#destroyed ||
				loadId !== this.#loadId ||
				generation !== this.#documentGeneration ||
				this.#state.loading ||
				this.#state.edit.busy ||
				this.#sharedHistory ||
				!version.mayShow()
			)
				throw new DOMException('The drawing changed while a version was read.', 'AbortError');
		};
		assertCurrent();
		if (!history || this.#sourceFormat !== 'vsdx' || this.#state.document?.format !== 'vsdx')
			throw new Error('Open a .vsdx file before showing a version of it.');
		const place = await version.read(async (pages, parser) => {
			const document = await this.#parseRemote(version.bytes, pages && { pages }, parser);
			markValidatedDocument(document);
			if (document.format !== 'vsdx') throw new Error('A version cannot change the source format.');
			void prepareVisioCharts(document)?.catch(() => undefined);
			return document;
		});
		assertCurrent();
		const before = this.#state;
		const { visible, searchIndex, next } = place(before, shownOf, snapshotSelection);
		version.record(history);
		this.#visible = visible;
		this.#searchIndex = searchIndex;
		const now = ++this.#documentGeneration;
		this.#renames = version.where;
		let isShown: boolean;
		try {
			isShown = this.#change({ ...next, edit: history.state, error: null });
		} finally {
			this.#renames = undefined;
		}
		const { document, pageIndex } = next;
		if (isShown && pageIndex !== before.pageIndex) this.#emit('page-change', pageIndex);
		if (isShown && now === this.#documentGeneration)
			this.#emit('document-change', { document, dirty: history.state.dirty, kind: 'remote' });
	}
	async redo(): Promise<void> {
		if (this.#sharedHistory) {
			this.#assertAlive();
			if (!this.canEdit) throw new Error('The drawing is read-only.');
			await this.#sharedHistory.redo();
			return;
		}
		return this.#mutate('redo');
	}
	cancelEdit(): void {
		this.#assertAlive();
		if (!this.#state.edit.busy) {
			// Browser clipboard reads/writes are pending while the editor itself is idle.
			++this.#editId;
			this.#clipboard.reset();
			this.#change({ clipboard: EMPTY_CLIPBOARD_STATE });
			return;
		}
		this.#invalidateEdit();
		this.parser.cancel?.();
		this.#change({ edit: this.#sourceEditState() });
	}
	/** Told when `markClean` runs: the viewer around it then knows that the host stored the drawing. */
	onMarkClean: (() => void) | undefined;
	/**
	 * Declare the current content saved, for hosts that persist `exportVsdx()` themselves. Clears
	 * `edit.dirty` and emits `document-change` with `dirty: false` and kind `save`. Later edits
	 * and undo steps are measured against this point.
	 */
	markClean(): void {
		this.#assertAlive();
		const history = this.#history;
		const document = this.#state.document;
		if (!history || !document || this.#sourceFormat !== 'vsdx' || document.format !== 'vsdx')
			return;
		if (this.#state.edit.busy || this.#state.loading)
			throw new Error('Wait for the current document operation before marking the drawing saved.');
		const was = this.#state.edit.dirty;
		this.onMarkClean?.();
		history.markClean();
		this.#change({ edit: this.#sourceEditState() });
		if (was) this.#emit('document-change', { document, dirty: false, kind: 'save' });
	}
	/** A binary copy is an export only. It cannot advance VSDX history. */
	async exportLegacyText(pageId: string, shapeId: string, text: string): Promise<Uint8Array> {
		return this.exportLegacyCopy([{ type: 'replace-plain-text', pageId, shapeId, text }]);
	}
	async exportLegacyCopy(edits: readonly LegacyVsdEdit[]): Promise<Uint8Array> {
		this.#assertAlive();
		const history = this.#history;
		const snapshot = history?.current;
		const available = () =>
			this.canEdit &&
			!this.#state.loading &&
			!this.#state.edit.busy &&
			history === this.#history &&
			history?.current === snapshot &&
			this.#sourceFormat === 'vsd' &&
			this.#state.document?.format === 'vsd';
		if (!snapshot || !available()) throw new Error('A binary Visio source is required.');
		const commands = edits.map((item) => ({ ...item }));
		const { saveLegacyVsdCopy } = await import('ooxml-core/visio/load');
		if (!available()) throw new Error('The drawing changed while creating the copy.');
		const bytes = await saveLegacyVsdCopy(
			snapshot.bytes,
			commands,
			this.limits ? { limits: this.limits } : {},
		);
		this.#assertAlive();
		if (!available()) throw new Error('The drawing changed while creating the copy.');
		return bytes;
	}
	exportVsdx(): VsdxExportResult {
		this.#assertAlive();
		if (!this.#history || this.#sourceFormat !== 'vsdx' || this.#state.document?.format !== 'vsdx')
			throw new Error('Open a .vsdx file before downloading a copy.');
		if (this.#state.edit.busy || this.#state.loading)
			throw new Error('Wait for the current document operation before downloading.');
		return this.#history.export();
	}
	#invalidateEdit(): void {
		++this.#editId;
		this.editor.cancel?.();
	}
	#sourceEditState(): ViewerEditState {
		return this.#sourceFormat === 'vsdx' && this.#state.document?.format === 'vsdx'
			? (this.#history?.state ?? EMPTY_EDIT_STATE)
			: EMPTY_EDIT_STATE;
	}
	#creationContext(allowBusy = false): CreationContext | undefined {
		if (
			this.#destroyed ||
			!this.canEdit ||
			!this.#history ||
			this.#sourceFormat !== 'vsdx' ||
			this.#state.document?.format !== 'vsdx' ||
			this.#state.loading ||
			(!allowBusy && this.#state.edit.busy)
		)
			return undefined;
		const revision = this.#revision;
		try {
			const pageId = this.#state.document.pages[this.#state.pageIndex]?.id;
			if (!pageId || this.#destroyed || revision !== this.#revision) return undefined;
			return Object.freeze({
				sourceGeneration: this.#sourceGeneration,
				documentGeneration: this.#documentGeneration,
				operationGeneration: this.#editId,
				selectionIntent: this.#selectionIntent,
				viewIntent: this.#viewIntent,
				pageId,
				pageIndex: this.#state.pageIndex,
			});
		} catch {
			return undefined;
		}
	}
	#replacementContext(allowBusy = false): ReplacementContext | undefined {
		const context = this.#creationContext(allowBusy);
		if (!context) return undefined;
		return Object.freeze({
			sourceGeneration: context.sourceGeneration,
			documentGeneration: context.documentGeneration,
			operationGeneration: context.operationGeneration,
			selectionIntent: context.selectionIntent,
			navigationIntent: this.#replacementNavigation,
			pageId: context.pageId,
			pageIndex: context.pageIndex,
		});
	}
	#requireReplacement(context: ReplacementContext, allowBusy = false): ReplacementContext {
		const current = this.#replacementContext(allowBusy);
		if (!current || !sameReplacementContext(context, current)) throw replacementCancelled();
		return current;
	}
	#navigateReplacement(
		occurrence: VisioTextOccurrence,
		context: ReplacementContext,
	): ReplacementContext {
		this.#requireReplacement(context);
		const target = visioTextOccurrenceSelection(this.#state.document!, occurrence);
		if (!target) throw new Error('The replacement occurrence target is no longer available.');
		const selectedShapes = snapshotSelection(
			this.#state.document,
			target.pageIndex,
			[target.selection],
			this.#visible,
		);
		this.#requireReplacement(context);
		const expected = Object.freeze({
			...context,
			pageId: target.selection.pageId!,
			pageIndex: target.pageIndex,
			navigationIntent: ++this.#replacementNavigation,
		});
		if (!this.#change({ pageIndex: target.pageIndex, selectedShapes }))
			throw replacementCancelled();
		this.#requireReplacement(expected);
		this.#emit('shape-select', selectedShapes[0] ?? null);
		this.#requireReplacement(expected);
		if (target.pageIndex !== context.pageIndex) this.#emit('page-change', target.pageIndex);
		return this.#requireReplacement(expected);
	}
	async #applyReplacement(
		edits: readonly VisioEdit[],
		next: VisioTextOccurrence | undefined,
		context: ReplacementContext,
		owner: object,
	): Promise<ReplacementContext> {
		this.#requireReplacement(context);
		const commands = snapshotEdits(edits);
		this.#requireReplacement(context);
		let completed: ReplacementContext | undefined;
		await this.#mutate(
			'edit',
			commands,
			undefined,
			next
				? { pageId: next.pageId, shapeIds: Object.freeze([next.shapeId]), navigate: true }
				: undefined,
			true,
			undefined,
			{
				context,
				owner,
				...(next ? { next } : {}),
				complete: (accepted) => {
					completed = accepted;
				},
			},
		);
		if (!completed) throw replacementCancelled();
		return this.#requireReplacement(completed);
	}
	#cancelReplacement(owner: object): void {
		const operation = this.#replacementOperation;
		if (
			!this.#destroyed &&
			!this.#state.loading &&
			this.#state.edit.busy &&
			operation?.owner === owner &&
			operation.id === this.#editId &&
			operation.source === this.#sourceGeneration &&
			operation.document === this.#documentGeneration
		)
			this.cancelEdit();
	}
	#creationCurrent(
		context: CreationContext,
		operation: number,
		document = context.documentGeneration,
	): boolean {
		const current = this.#creationContext(true);
		return (
			!!current &&
			sameCreationContext(
				{ ...context, operationGeneration: operation, documentGeneration: document },
				current,
			)
		);
	}
	async #mutate(
		operation:
			| 'edit'
			| 'undo'
			| 'redo'
			| 'remote'
			| { kind: 'edit' | 'remote'; mayCommit: () => boolean; local?: boolean; fresh?: boolean },
		commands?: readonly VisioEdit[],
		remote?: Uint8Array,
		postSelection?: PostEditSelection,
		strictSelectionIntent = false,
		creation?: CreationContext,
		replacement?: ReplacementMutation,
		remoteChange?: RemoteSourceChange,
		geometry?: VisioGeometryExpectation,
	): Promise<void> {
		this.#assertAlive();
		const kind = typeof operation === 'string' ? operation : operation.kind;
		if (kind !== 'remote' && !this.canEdit) throw new Error('The drawing is read-only.');
		const history = this.#history;
		if (!history || this.#sourceFormat !== 'vsdx' || this.#state.document?.format !== 'vsdx')
			throw new Error('Open a .vsdx file before editing.');
		if (this.#state.loading || this.#state.edit.busy)
			throw new Error('Another document operation is in progress.');
		const refused = commands && visioProtectionRefusal(this.#state.document, commands);
		if (refused) throw new Error(refused);
		const move = kind === 'undo' || kind === 'redo' ? history.plan(kind) : undefined;
		if ((kind === 'undo' || kind === 'redo') && !move) return;
		const selectionIntent = this.#selectionIntent;
		const clipboardPageIndex = this.#state.pageIndex;
		let recorded = move && this.#selectionHistory.get(move.step);
		const id = ++this.#editId;
		// Set ownership before publishing busy: host subscribers may cancel and start another edit.
		this.#replacementOperation = replacement
			? {
					owner: replacement.owner,
					id,
					source: this.#sourceGeneration,
					document: this.#documentGeneration,
				}
			: undefined;
		const loadId = this.#loadId;
		const current = () =>
			!this.#destroyed &&
			id === this.#editId &&
			loadId === this.#loadId &&
			history === this.#history;
		const assertCurrent = () => {
			if (!current())
				throw new DOMException('The diagram edit was superseded or cancelled.', 'AbortError');
		};
		this.#change({ edit: Object.freeze({ ...history.state, busy: true }) });
		assertCurrent();
		let completionGeneration = -1;
		let completionPageId: string | undefined;
		try {
			let document: VisioDocument;
			let edited: Awaited<ReturnType<CancellableEditor>> | undefined;
			let replayed: ReplayedMove | undefined;
			if (kind === 'edit') {
				edited = await this.editor(Uint8Array.from(history.current.bytes), commands!);
				assertCurrent();
				if (edited.bytes.byteLength > MAX_INPUT_BYTES)
					throw new Error('The modified VSDX exceeds 32 MiB.');
				document = edited.document;
			} else if (kind === 'remote') {
				if (remote!.byteLength > MAX_INPUT_BYTES)
					throw new Error('The shared VSDX exceeds 32 MiB.');
				document = await this.#parseRemote(remote!, remoteChange);
			} else {
				if (move!.replay) {
					// Others changed the drawing since: only the step itself is undone or done again in it.
					const { replayStep } = await import('./replay-step');
					[replayed, recorded] = await replayStep(move!, recorded);
					assertCurrent();
				}
				document = await this.parser(Uint8Array.from(replayed?.bytes ?? move!.target.bytes));
			}
			assertCurrent();
			const restored = recorded;
			if (kind !== 'remote') assertViewableDocument(document);
			markValidatedDocument(document);
			if (document.format !== 'vsdx')
				throw new Error('A VSDX edit or history operation cannot change the source format.');
			if (geometry) assertVisioGeometryExpectation(document, geometry);
			if (edited && !edited.changedParts.length) {
				if (replacement)
					this.#requireReplacement({ ...replacement.context, operationGeneration: id }, true);
				this.#change({ edit: history.state });
				if (creation && !this.#creationCurrent(creation, id)) throw creationCancelled();
				if (replacement) {
					const context = this.#requireReplacement({
						...replacement.context,
						operationGeneration: id,
					});
					// Revalidated owned navigation is allowed even when the source writer returns exact bytes.
					replacement.complete(
						replacement.next ? this.#navigateReplacement(replacement.next, context) : context,
					);
				}
				return;
			}
			// An edit can take a page or layer away together with the override on it.
			const layerVisibilityOverrides = survivingOverrides(
				document,
				this.#state.layerVisibilityOverrides,
			);
			const { visible, searchIndex, search } = shownOf(
				document,
				layerVisibilityOverrides,
				this.#state.search.query,
			);
			// Charts new to the drawing draw as frames until their painter has loaded.
			if (kind === 'remote') void prepareVisioCharts(document)?.catch(() => undefined);
			const oldPageIndex = this.#state.pageIndex;
			const currentPageId = this.#state.document?.pages[oldPageIndex]?.id;
			assertCurrent();
			if (oldPageIndex !== this.#state.pageIndex)
				throw new DOMException('The diagram page was superseded.', 'AbortError');
			const beforeSelection = this.#state.selectedShapes;
			const restoreSelection =
				restored &&
				restored.intent === selectionIntent &&
				selectionIntent === this.#selectionIntent &&
				(kind === 'undo'
					? (restored.afterPageId ?? restored.pageId)
					: (restored.beforePageId ?? restored.pageId)) === currentPageId;
			const requestedPageId = postSelection?.navigate
				? postSelection.pageId
				: restoreSelection
					? kind === 'undo'
						? (restored.beforePageId ?? restored.pageId)
						: (restored.afterPageId ?? restored.pageId)
					: currentPageId;
			const foundPageIndex = document.pages.findIndex((page) => page.id === requestedPageId);
			const pageIndex =
				foundPageIndex >= 0
					? foundPageIndex
					: Math.min(oldPageIndex, Math.max(0, document.pages.length - 1));
			const requestedSelection =
				restored && restoreSelection
					? kind === 'undo'
						? restored.before
						: restored.after
					: beforeSelection;
			const usePostSelection =
				postSelection &&
				selectionIntent === this.#selectionIntent &&
				(postSelection.navigate || postSelection.pageId === currentPageId) &&
				foundPageIndex >= 0;
			const selection = usePostSelection
				? postSelection.shapeIds.flatMap((id) => {
						if (replacement?.next) {
							const target = visioTextOccurrenceSelection(document, replacement.next);
							if (!target) throw new Error('The next replacement target is no longer available.');
							return target.selection;
						}
						const shape = document.pages[pageIndex]?.shapes.find((shape) => shape.id === id);
						return shape ? [{ id: shape.id, name: shape.name, pageId: postSelection.pageId }] : [];
					})
				: requestedSelection;
			const selectedShapes = snapshotSelection(document, pageIndex, selection, visible);
			const selectionChanged = !sameSelection(beforeSelection, selectedShapes);
			const characters = selectionChanged
				? [...beforeSelection, ...selectedShapes].reduce(
						(sum, shape) => sum + shape.id.length + shape.name.length + (shape.pageId?.length ?? 0),
						0,
					)
				: 0;
			if (usePostSelection && characters > 1_000_000)
				throw new Error('The selection exceeds the bounded duplicate undo metadata limit.');
			// No external callbacks occur between history acceptance and model acceptance.
			if (typeof operation !== 'string' && (!operation.mayCommit() || !this.canEdit))
				throw new DOMException('The text edit was cancelled.', 'AbortError');
			assertCurrent();
			if (creation && !this.#creationCurrent(creation, id)) throw creationCancelled();
			if (replacement)
				this.#requireReplacement({ ...replacement.context, operationGeneration: id }, true);
			if (
				strictSelectionIntent &&
				(selectionIntent !== this.#selectionIntent || clipboardPageIndex !== this.#state.pageIndex)
			)
				throw new DOMException('The selection edit was superseded or cancelled.', 'AbortError');
			let step = move?.step;
			if (edited) step = history.append(edited.bytes, edited.diagnostics);
			else if (kind === 'remote') {
				step = history.append(remote!, []);
				if (
					typeof operation !== 'string' &&
					(operation.fresh ||
						document.vba?.hasProject ||
						document.vba?.suspicious ||
						this.#state.document?.vba?.hasProject ||
						this.#state.document?.vba?.suspicious)
				)
					history.startRecoveryHistory();
			} else {
				history.accept(move!, replayed);
				if (replayed && restored) this.#selectionHistory.set(step!, restored);
			}
			if (
				(edited || kind === 'remote') &&
				foundPageIndex >= 0 &&
				(selectionChanged || (replacement && pageIndex !== oldPageIndex))
			) {
				// Pruning and explicit post-edit selection form history edges; other edits keep selection.
				// Weak keys follow the bounded source history; each edge retains at most 1M characters.
				if (characters <= 1_000_000)
					this.#selectionHistory.set(step!, {
						pageId: currentPageId!,
						...(replacement ? { beforePageId: currentPageId!, afterPageId: requestedPageId! } : {}),
						before: beforeSelection,
						after: selectedShapes,
						intent: this.#selectionIntent,
					});
			}
			this.#visible = visible;
			this.#searchIndex = searchIndex;
			++this.#documentGeneration;
			completionGeneration = this.#documentGeneration;
			completionPageId = requestedPageId;
			if (
				this.#change({
					document,
					edit: history.state,
					search,
					selectedShapes,
					error: null,
					pageIndex,
					layerVisibilityOverrides,
				}) &&
				current()
			) {
				if (usePostSelection) this.#emit('shape-select', selectedShapes[0] ?? null);
				if (
					current() &&
					pageIndex !== oldPageIndex &&
					(!replacement ||
						(this.#state.pageIndex === pageIndex && this.#selectionIntent === selectionIntent))
				)
					this.#emit('page-change', pageIndex);
				if (current())
					this.#emit('document-change', {
						document,
						dirty: history.state.dirty,
						kind: typeof operation !== 'string' && operation.local ? 'edit' : kind,
					});
			}
		} catch (cause) {
			if (!current())
				throw new DOMException('The diagram edit was superseded or cancelled.', 'AbortError');
			if (
				(strictSelectionIntent || typeof operation !== 'string') &&
				cause instanceof DOMException &&
				cause.name === 'AbortError'
			) {
				this.#change({ edit: history.state });
				throw cause;
			}
			const error = cause instanceof Error ? cause : new Error(String(cause));
			this.#change({ edit: Object.freeze({ ...history.state, error }) });
			throw error;
		}
		if (strictSelectionIntent) {
			const context = this.#clipboardContext();
			if (
				!current() ||
				!context ||
				context.documentGeneration !== completionGeneration ||
				context.operationGeneration !== id ||
				context.selectionIntent !== selectionIntent ||
				context.pageId !== completionPageId
			)
				throw new DOMException('The selection edit was superseded or cancelled.', 'AbortError');
		}
		if (creation && !this.#creationCurrent(creation, id, completionGeneration))
			throw creationCancelled();
		if (replacement) {
			const context = this.#replacementContext();
			if (
				!context ||
				!sameReplacementContext(
					{
						...replacement.context,
						operationGeneration: id,
						documentGeneration: completionGeneration,
						pageId: completionPageId!,
						pageIndex: context.pageIndex,
					},
					context,
				)
			)
				throw replacementCancelled();
			replacement.complete(context);
		}
	}
	#assertAlive(): void {
		if (this.#destroyed) throw new Error('The viewer has been destroyed.');
	}
	#change(patch: Partial<ViewerState>): boolean {
		const shared = this.#sharedHistory;
		let change =
			shared && patch.edit && patch.edit.sourceAvailable
				? {
						...patch,
						edit: Object.freeze({
							...patch.edit,
							canUndo: shared.canUndo(),
							canRedo: shared.canRedo(),
						}),
					}
				: patch;
		// A drawing too large to edit opens read-only, and one that others grew past the limit
		// turns read-only with it; an edit made here that would do so is refused.
		if (change.document !== undefined && !!editSizeLimit(change.document) !== this.#sizeReadOnly) {
			this.#sizeReadOnly = !this.#sizeReadOnly;
			change = { ...change, canEdit: this.#editPermitted() };
		}
		if (this.#state.tool !== 'pointer' || (change.tool && change.tool !== 'pointer')) {
			const merged = { ...this.#state, ...change };
			if (merged.tool !== 'pointer' && !canEditDiagram(merged))
				change = { ...change, tool: 'pointer' };
		}
		const revision = ++this.#revision;
		if (
			(change.zoom !== undefined && change.zoom !== this.#state.zoom) ||
			(change.pageIndex !== undefined && change.pageIndex !== this.#state.pageIndex) ||
			(change.layerVisibilityOverrides !== undefined &&
				change.layerVisibilityOverrides !== this.#state.layerVisibilityOverrides)
		)
			++this.#viewIntent;
		const invalidatesClipboard = [
			'document',
			'edit',
			'loading',
			'pageIndex',
			'selectedShape',
			'selectedShapes',
			'layerVisibilityOverrides',
		].some((key) => key in change);
		const previous = this.#state.selectedShapes;
		const requested =
			change.selectedShapes ??
			('selectedShape' in change
				? change.selectedShape
					? Object.freeze([Object.freeze({ ...change.selectedShape })])
					: EMPTY_SELECTION
				: undefined);
		const selectedShapes = requested && sameSelection(previous, requested) ? previous : requested;
		this.#state = Object.freeze({
			...this.#state,
			...change,
			...(invalidatesClipboard ? { clipboard: EMPTY_CLIPBOARD_STATE } : {}),
			...(selectedShapes
				? {
						selectedShapes,
						selectedShape: selectedShapes[0] ?? null,
					}
				: {}),
		});
		if (invalidatesClipboard) this.#clipboard.reset();
		for (const listener of [...this.#subscribers]) {
			if (this.#destroyed || revision !== this.#revision) break;
			if (this.#subscribers.has(listener)) this.#notify(() => listener(this.#state));
		}
		if (!this.#destroyed && revision === this.#revision && previous !== this.#state.selectedShapes)
			this.#emit('selection-change', this.#state.selectedShapes);
		// Transitions only, after subscribers saw the new state, compared with what hosts were last
		// told: a nested change that supersedes this one reports the net result once.
		if (!this.#destroyed && revision === this.#revision) this.#emitTransitions();
		if (!this.#destroyed && !this.#clipboardQueued) {
			this.#clipboardQueued = true;
			queueMicrotask(() => {
				this.#clipboardQueued = false;
				if (!this.#destroyed) this.#clipboard.refresh();
			});
		}
		return !this.#destroyed && revision === this.#revision;
	}
	#reportedDirty = false;
	#reportedEditable = false;
	#emitTransitions(): void {
		const dirty = this.#state.edit.dirty;
		if (dirty !== this.#reportedDirty) {
			this.#reportedDirty = dirty;
			this.#emit('dirty-change', dirty);
		}
		const editable = canEditDiagram(this.#state);
		if (!this.#destroyed && editable !== this.#reportedEditable) {
			this.#reportedEditable = editable;
			this.#emit('mode-change', editable ? 'edit' : 'view');
		}
	}
	#notify(callback: () => void): boolean {
		try {
			callback();
			return true;
		} catch (error) {
			try {
				this.listenerError(error);
			} catch {
				/* A host error reporter must not corrupt viewer state. */
			}
			return false;
		}
	}
	#emit<K extends keyof ViewerEvents>(name: K, detail: ViewerEvents[K]): void {
		const revision = this.#revision;
		for (const listener of [...this.#events]) {
			if (this.#destroyed || revision !== this.#revision) break;
			if (this.#events.has(listener)) this.#notify(() => listener(name, detail));
		}
	}
}
