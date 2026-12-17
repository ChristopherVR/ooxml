// The building blocks' actions model: one object of operations a host's own controls call, with
// `availability` saying which of them can do something now. Framework-neutral; each adapter
// exposes it as its native reactive value (`actions`).
import type { DocumentView, DocxEditorMode } from 'docx-web-component';
import type { EditorHandle } from './contract';

/** The operations whose availability the actions model reports. */
export const WORD_BUILDING_BLOCK_ACTIONS = [
	'undo',
	'redo',
	'zoomIn',
	'zoomOut',
	'previousPage',
	'nextPage',
	'save',
	'download',
] as const;
export type WordBuildingBlockActionId = (typeof WORD_BUILDING_BLOCK_ACTIONS)[number];

export interface WordBuildingBlockActions {
	/** Whether each operation would do something now (false before the canvas mounts). */
	readonly availability: Readonly<Record<WordBuildingBlockActionId, boolean>>;
	undo(): boolean;
	redo(): boolean;
	zoomIn(): boolean;
	zoomOut(): boolean;
	previousPage(): boolean;
	nextPage(): boolean;
	goToPage(page: number): boolean;
	setZoom(percent: number): boolean;
	setMode(mode: DocxEditorMode): void;
	setView(view: DocumentView): boolean;
	/** The saved document; the dirty state stays until `markClean()`. */
	save(): Promise<Blob>;
	/** Saves, downloads and marks the document clean. */
	download(fileName?: string): Promise<void>;
	markClean(): void;
}

/** What the availability is computed from: the mounted editor, or nothing before mount. */
export interface ActionSource {
	readonly handle: EditorHandle;
	readonly loading: boolean;
	readonly mounted: boolean;
	readonly canGoPrevious: boolean;
	readonly canGoNext: boolean;
	readonly zoom: number;
	readonly minZoom: number;
	readonly maxZoom: number;
}

export function actionAvailability(
	source: ActionSource,
): Record<WordBuildingBlockActionId, boolean> {
	const { handle, mounted, loading } = source;
	const ready = mounted && !loading;
	return {
		undo: ready && handle.canUndo(),
		redo: ready && handle.canRedo(),
		zoomIn: mounted && source.zoom < source.maxZoom,
		zoomOut: mounted && source.zoom > source.minZoom,
		previousPage: mounted && source.canGoPrevious,
		nextPage: mounted && source.canGoNext,
		save: ready,
		download: ready,
	};
}

/** Operations bound to `handle`, which reads the mounted editor at call time. */
export function buildingBlockActions(
	handle: EditorHandle,
	availability: Record<WordBuildingBlockActionId, boolean>,
): WordBuildingBlockActions {
	return {
		availability: Object.freeze({ ...availability }),
		undo: () => handle.undo(),
		redo: () => handle.redo(),
		zoomIn: () => handle.zoomIn(),
		zoomOut: () => handle.zoomOut(),
		previousPage: () => handle.previousPage(),
		nextPage: () => handle.nextPage(),
		goToPage: (page) => handle.goToPage(page),
		setZoom: (percent) => handle.setZoom(percent),
		setMode: (mode) => handle.setMode(mode),
		setView: (view) => handle.setView(view),
		save: () => handle.save(),
		download: (fileName) => handle.download(fileName),
		markClean: () => handle.markClean(),
	};
}
