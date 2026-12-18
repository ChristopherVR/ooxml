import { attachState, createStateStore } from 'ooxml-ui/bindings';
import * as officeTheme from 'ooxml-ui/theme';
import { EDITOR_STATE } from './editor-state';
import {
	deferredHandle,
	mountEditorSurface,
	type EditorHandle,
	type SurfaceOptions,
} from './index';
import type {
	DocxCollaborationState,
	DocxEditorMode,
	DocxSelectionRange,
	WordNavigationProps,
	WordStatusProps,
	WordToolbarProps,
} from 'docx-web-component';
import {
	actionAvailability,
	buildingBlockActions,
	type WordBuildingBlockActions,
} from './building-block-actions';
export {
	WORD_BUILDING_BLOCK_ACTIONS,
	type WordBuildingBlockActionId,
	type WordBuildingBlockActions,
} from './building-block-actions';
export interface BuildingBlockOptions extends SurfaceOptions {
	bytes?: Uint8Array | ArrayBuffer | undefined;
}
export interface CanvasProps {
	mount: (host: HTMLElement | null) => void;
	className?: string | undefined;
}
export interface BuildingBlockState {
	toolbarProps: WordToolbarProps | null;
	/** Page, view mode and page navigation callbacks. Null until the canvas mounts. */
	navigationProps: WordNavigationProps | null;
	/** Word count and zoom. Null until the canvas mounts. */
	statusProps: WordStatusProps | null;
	loading: boolean;
	error: Error | null;
	/** `view` while the document cannot be edited (`canEdit` off, `readOnly`, a role or a lock). */
	mode: DocxEditorMode;
	/** Unsaved changes since the last load, save or `markClean()`. */
	dirty: boolean;
	/** The body selection in automation positions; null before mount or outside the body. */
	selection: DocxSelectionRange | null;
	/** Who shares the document and whether it is synced; null before the canvas mounts. */
	collaboration: DocxCollaborationState | null;
	/** Operations for the host's own controls, with `availability` saying which can run now. */
	actions: WordBuildingBlockActions;
}
/** Framework-neutral engine lifetime. Each adapter owns its native reactive state. */
export function createBuildingBlockSession(initial: BuildingBlockOptions = {}) {
	let options = initial;
	let binding: ReturnType<typeof mountEditorSurface> | undefined;
	let unsubscribe: (() => void) | undefined;
	let lastBytes: BuildingBlockOptions['bytes'];
	let generation = 0;
	let currentHost: HTMLElement | null = null;
	let lastElement: unknown;
	const requireBinding = () => {
		if (!binding) throw new Error('Editor is not mounted');
		return binding;
	};
	// Every member reads the mounted engine at call time; `load` also reports loading and errors.
	const handle: EditorHandle = deferredHandle(() => binding);
	// The store a component's handle carries too: the state, collaboration and assistant hooks follow
	// the canvas through mount, unmount and remount with it.
	const store = createStateStore(EDITOR_STATE);
	attachState(handle, store);
	Object.defineProperty(handle, 'load', {
		value: (input: Uint8Array | ArrayBuffer) => load(input),
		enumerable: true,
	});
	const optionMode = (): DocxEditorMode =>
		options.canEdit !== true || options.readOnly ? 'view' : 'edit';
	let state: BuildingBlockState = {
		toolbarProps: null,
		navigationProps: null,
		statusProps: null,
		loading: false,
		error: null,
		mode: 'view',
		dirty: false,
		selection: null,
		collaboration: null,
		actions: buildingBlockActions(handle, {
			undo: false,
			redo: false,
			zoomIn: false,
			zoomOut: false,
			previousPage: false,
			nextPage: false,
			save: false,
			download: false,
		}),
	};
	const listeners = new Set<(state: BuildingBlockState) => void>();
	const publish = (patch: Partial<BuildingBlockState>) => {
		const next: BuildingBlockState = {
			...state,
			...patch,
			mode: binding ? binding.getMode() : optionMode(),
		};
		if (
			(Object.keys(next) as (keyof BuildingBlockState)[]).every((key) => next[key] === state[key])
		)
			return;
		state = next;
		for (const listener of listeners) listener(state);
	};
	// Snapshots of equal data keep their identity, so hosts re-render only on a real change. Their
	// callbacks read the live editor, so an older snapshot of the same engine stays valid.
	const stable = <T extends object>(previous: T | null, next: T | null, same: boolean): T | null =>
		previous && next && same && JSON.stringify(previous) === JSON.stringify(next) ? previous : next;
	const refresh = () => {
		const element = binding?.element ?? null;
		const same = lastElement === element;
		lastElement = element;
		const navigationProps = stable(
			state.navigationProps,
			binding?.getNavigationProps() ?? null,
			same,
		);
		const statusProps = stable(state.statusProps, binding?.getStatusProps() ?? null, same);
		const loading = binding?.element.loading ?? false;
		const availability = actionAvailability({
			handle,
			loading,
			mounted: Boolean(binding),
			canGoPrevious: navigationProps?.canGoPrevious ?? false,
			canGoNext: navigationProps?.canGoNext ?? false,
			zoom: statusProps?.zoom ?? 100,
			minZoom: statusProps?.minZoom ?? 100,
			maxZoom: statusProps?.maxZoom ?? 100,
		});
		const sameActions = JSON.stringify(availability) === JSON.stringify(state.actions.availability);
		publish({
			toolbarProps: stable(state.toolbarProps, binding?.getToolbarProps() ?? null, same),
			navigationProps,
			statusProps,
			loading,
			...(loading ? { error: null } : {}),
			dirty: binding?.dirty ?? false,
			selection: stable(state.selection, binding?.getSelection() ?? null, same),
			collaboration: stable(state.collaboration, binding?.element.collaborationState ?? null, same),
			actions: sameActions ? state.actions : buildingBlockActions(handle, availability),
		});
	};
	const effective = (): SurfaceOptions => ({
		...options,
		onDocumentError: (error) => {
			publish({ error });
			options.onDocumentError?.(error);
		},
		onDirtyChange: (dirty) => {
			refresh();
			options.onDirtyChange?.(dirty);
		},
		onCollaborationChange: (collaboration) => {
			refresh();
			options.onCollaborationChange?.(collaboration);
		},
		onReadOnlyChange: (readOnly, detail) => {
			refresh();
			options.onReadOnlyChange?.(readOnly, detail);
		},
	});
	const load = async (input: Uint8Array | ArrayBuffer) => {
		const mounted = requireBinding();
		const token = ++generation;
		publish({ loading: true, error: null });
		try {
			await mounted.load(input);
		} catch (cause) {
			if (token === generation && binding === mounted)
				publish({ error: cause instanceof Error ? cause : new Error(String(cause)) });
			throw cause;
		} finally {
			if (token === generation && binding === mounted) refresh();
		}
	};
	const loadOptions = () => {
		if (!binding || !options.bytes || lastBytes === options.bytes) return;
		lastBytes = options.bytes;
		void load(options.bytes).catch(() => {
			/* The state and document error callback report it. */
		});
	};
	const mount = (host: HTMLElement | null) => {
		if (host === currentHost) return;
		currentHost = host;
		++generation;
		unsubscribe?.();
		unsubscribe = undefined;
		const last = binding;
		binding = undefined;
		// Before the editor leaves its room, so a join is kept for the next canvas.
		store.detach();
		last?.destroy();
		lastBytes = undefined;
		if (host) {
			binding = mountEditorSurface(host, effective());
			unsubscribe = binding.subscribe(refresh);
			store.attach(binding.element);
		}
		refresh();
		if (host) options.onReady?.(handle);
		loadOptions();
	};
	return {
		canvasProps: { mount } satisfies CanvasProps,
		handle,
		get state() {
			return state;
		},
		subscribe(listener: (state: BuildingBlockState) => void) {
			listeners.add(listener);
			listener(state);
			return () => {
				listeners.delete(listener);
			};
		},
		update(next: BuildingBlockOptions) {
			if (options.documentModel !== next.documentModel) publish({ error: null });
			options = next;
			binding?.update(effective());
			refresh();
			loadOptions();
		},
		destroy() {
			mount(null);
			listeners.clear();
		},
	};
}
export type {
	ReadAloudIssue,
	ReadAloudStart,
	WordNavigationProps,
	WordStatusProps,
	WordToolbarProps,
} from 'docx-web-component';

/** Keep optional native controls on the shared Office styles without making old viewer imports fail. */
export function prepareWordToolbar(host: HTMLElement | null): void {
	if (!host) return;
	const prepare: unknown = Reflect.get(officeTheme, 'prepareOfficeUiBlock');
	if (typeof prepare === 'function') {
		(prepare as (host: HTMLElement, kind: 'toolbar', product: 'docx') => void)(
			host,
			'toolbar',
			'docx',
		);
	} else {
		officeTheme.installOfficeUiTheme(host.ownerDocument);
		host.setAttribute('data-office-block', 'toolbar');
		host.setAttribute('data-office-product', 'docx');
	}
}
