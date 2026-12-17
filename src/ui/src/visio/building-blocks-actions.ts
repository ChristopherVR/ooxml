import { visioSelectionIsOnPage } from 'ooxml-core/visio/ui';
import type { ViewerState } from './controller';
import type { DiagramToolbarHostCallbacks } from './building-blocks-toolbar';

/**
 * Framework-free availability of every building-block action: whether it would run now and, when
 * not, why. Reasons are codes, not English, so a host shows its own feedback in its own language.
 * The flat `can...` flags of `diagramToolbarProps` are `actions[id].available`.
 */
export type DiagramActionFailureCode =
	/** No drawing yet, or one is still loading. */
	| 'not-ready'
	/** Another edit is still being applied. */
	| 'busy'
	/** Editing is off: host permission, a `viewer` role, a read-only file or `capabilities.edit`. */
	| 'read-only'
	/** The drawing has no editable source (a legacy or converted format): view only. */
	| 'no-source'
	| 'no-page'
	| 'no-selection'
	/** Grouping needs at least two shapes. */
	| 'needs-multiple'
	/** The selection includes a shape of another page. */
	| 'off-page'
	| 'nothing-to-undo'
	| 'nothing-to-redo'
	/** The zoom is already at its limit. */
	| 'zoom-limit'
	/** The host did not supply the callback that renders this dialog. */
	| 'not-enabled';

export type DiagramActionId =
	| 'undo'
	| 'redo'
	| 'duplicate'
	| 'group'
	| 'ungroup'
	| 'delete'
	| 'cut'
	| 'copy'
	| 'paste'
	| 'draw'
	| 'zoomIn'
	| 'zoomOut'
	| 'fit'
	| 'openFile'
	| 'pageSetup'
	| 'settings'
	| 'share';

export interface DiagramActionState {
	/** The action would run now; when false, `reason` says why. */
	readonly available: boolean;
	readonly reason?: DiagramActionFailureCode;
	/** The control only asks the host to show its own dialog (the building blocks mount none). */
	readonly needsHostUi: boolean;
}
export type DiagramActions = Readonly<Record<DiagramActionId, DiagramActionState>>;

const MAX_ZOOM = 8;
const MIN_ZOOM = 0.1;

export function describeDiagramActions(
	state: Pick<
		ViewerState,
		'canEdit' | 'edit' | 'loading' | 'document' | 'pageIndex' | 'zoom' | 'selectedShapes'
	>,
	callbacks: DiagramToolbarHostCallbacks = {},
): DiagramActions {
	const page = state.document?.pages[state.pageIndex];
	const selected = state.selectedShapes.length;
	type Code = DiagramActionFailureCode | undefined;
	const unless = (ok: boolean, code: DiagramActionFailureCode): Code => (ok ? undefined : code);
	const ready = unless(!state.loading && !!state.document, 'not-ready');
	const busy = unless(!state.edit.busy, 'busy');
	const source = unless(state.edit.sourceAvailable, 'no-source');
	const permission = unless(state.canEdit !== false, 'read-only');
	const noPage = unless(!!page, 'no-page');
	const selection = unless(selected > 0, 'no-selection');
	const onPage = unless(
		!page || state.selectedShapes.every((shape) => visioSelectionIsOnPage(shape, page.id)),
		'off-page',
	);
	const edit: Code[] = [ready, busy, permission, source];
	const entry = (
		needsHostUi: boolean,
		...conditions: (DiagramActionFailureCode | undefined)[]
	): DiagramActionState => {
		const reason = conditions.find((code) => code !== undefined);
		return reason === undefined
			? { available: true, needsHostUi }
			: { available: false, reason, needsHostUi };
	};
	const host = (callback: (() => void) | undefined) =>
		entry(true, unless(!!callback, 'not-enabled'));
	return {
		undo: entry(false, ...edit, unless(state.edit.canUndo, 'nothing-to-undo')),
		redo: entry(false, ...edit, unless(state.edit.canRedo, 'nothing-to-redo')),
		duplicate: entry(false, ...edit, selection),
		group: entry(false, ...edit, selection, unless(selected > 1, 'needs-multiple')),
		ungroup: entry(false, ...edit, selection),
		delete: entry(false, ...edit, noPage, selection, onPage),
		cut: entry(false, ...edit, noPage, selection, onPage),
		copy: entry(false, ready, busy, source, noPage, selection, onPage),
		paste: entry(false, ...edit, noPage),
		draw: entry(false, ...edit, noPage),
		zoomIn: entry(false, noPage, unless(state.zoom < MAX_ZOOM, 'zoom-limit')),
		zoomOut: entry(false, noPage, unless(state.zoom > MIN_ZOOM, 'zoom-limit')),
		fit: entry(false, noPage),
		openFile: host(callbacks.onOpenFile),
		pageSetup: host(callbacks.onOpenPageSetup),
		settings: host(callbacks.onOpenSettings),
		share: host(callbacks.onOpenShareDialog),
	};
}
