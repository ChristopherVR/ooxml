import { attachState, createStateStore } from 'ooxml-ui/bindings';
import {
	eventKeys,
	mountViewer,
	VIEWER_CONTRACT,
	viewerHandle,
	viewerStateSource,
	type MountedViewer,
	type ViewerCallbacks,
	type ViewerEvents,
	type ViewerHandle,
	type ViewerOptions,
	type ViewerState,
	type VisioShapeSelection,
	type VisioThemeColors,
	type VisioThemeMode,
	type VisioViewerMode,
} from './common';

type VisioDocument = ViewerEvents['document-load'];

/**
 * Named callback slots, the same in every Visio binding's vanilla controller. Each is called after
 * the matching `events` callback; replace any of them with `update()`.
 */
export interface VisioViewerCallbacks {
	/** The viewer is mounted and its handle works (called once, before `createVisioViewer` returns). */
	onReady?: ((viewer: VisioViewerInstance) => void) | undefined;
	onLoad?: ((document: VisioDocument) => void) | undefined;
	onError?: ((error: Error) => void) | undefined;
	onDirtyChange?: ((dirty: boolean) => void) | undefined;
	onModeChange?: ((mode: VisioViewerMode) => void) | undefined;
	onPageChange?: ((pageIndex: number) => void) | undefined;
	onZoomChange?: ((zoom: number) => void) | undefined;
	onSelectionChange?: ((selection: readonly VisioShapeSelection[]) => void) | undefined;
}
export interface VisioViewerOptions extends ViewerOptions, VisioViewerCallbacks {}

const SLOTS = {
	'document-load': 'onLoad',
	'document-error': 'onError',
	'dirty-change': 'onDirtyChange',
	'mode-change': 'onModeChange',
	'page-change': 'onPageChange',
	'zoom-change': 'onZoomChange',
	'selection-change': 'onSelectionChange',
} as const satisfies Partial<Record<keyof ViewerEvents, keyof VisioViewerCallbacks>>;

/** The zero-framework controller: every handle member plus state, events and setters. */
export interface VisioViewerInstance extends ViewerHandle {
	/** The controller's state (page, zoom, selection, search, edit and undo); `null` once destroyed. */
	getState(): ViewerState | null;
	/** Called now and on every state change; returns the unsubscribe function. */
	subscribe(listener: (state: ViewerState) => void): () => void;
	/** Listen to one viewer event; returns the unsubscribe function. */
	on<K extends keyof ViewerEvents>(
		name: K,
		listener: (detail: ViewerEvents[K]) => void,
	): () => void;
	/** Patch properties and callbacks; omitted ones keep their current value. */
	update(options: VisioViewerOptions): void;
	setTheme(theme: VisioThemeMode, colors?: VisioThemeColors | null): void;
	setLocale(locale: string): void;
	setEditable(canEdit: boolean): void;
	setReadOnly(readOnly: boolean): void;
	readonly destroyed: boolean;
	/** Unmounts the viewer and drops every listener. Safe to call twice. */
	destroy(): void;
}

/**
 * Mount `<visio-viewer>` into `container` without a framework. The returned controller owns the
 * element: call `destroy()` when the host goes away.
 */
export function createVisioViewer(
	container: HTMLElement,
	options: VisioViewerOptions = {},
): VisioViewerInstance {
	let current: VisioViewerOptions = { ...options };
	const listeners = new Map<keyof ViewerEvents, Set<(detail: never) => void>>();
	const events = {} as ViewerCallbacks;
	for (const name of eventKeys) {
		Object.assign(events, {
			[name]: (detail: unknown) => {
				// The host's own `events` callback decides a cancelable event: `false` cancels it.
				const result = (current.events?.[name] as ((value: unknown) => unknown) | undefined)?.(
					detail,
				);
				const slot = SLOTS[name as keyof typeof SLOTS] as keyof VisioViewerCallbacks | undefined;
				if (slot && slot !== 'onReady')
					(current[slot] as ((value: unknown) => void) | undefined)?.(detail);
				for (const listener of [...(listeners.get(name) ?? [])])
					(listener as (value: unknown) => void)(detail);
				return result;
			},
		});
	}
	const properties = (input: VisioViewerOptions): ViewerOptions => {
		const {
			events: _events,
			onReady: _ready,
			onLoad: _load,
			onError: _error,
			onDirtyChange: _dirty,
			onModeChange: _mode,
			onPageChange: _page,
			onZoomChange: _zoom,
			onSelectionChange: _selection,
			...rest
		} = input;
		return rest;
	};
	let binding: MountedViewer | undefined = mountViewer(container, {
		...properties(current),
		events,
	});
	const handle = viewerHandle(() => binding);
	const state = viewerStateSource(() => binding);
	// What `createVisioCollaboration` and `createVisioAssistant` follow: it ends before the element
	// does, so destroying the viewer does not read as the user leaving the room.
	const store = createStateStore(VIEWER_CONTRACT.state!);
	store.attach(binding.element);
	attachState(handle, store);
	const update = (patch: VisioViewerOptions) => {
		if (!binding) throw new Error('The viewer has been destroyed.');
		current = { ...current, ...patch };
		binding.update(properties(patch));
	};
	const instance = Object.assign(handle, {
		getState: () => state.getSnapshot(),
		subscribe(listener: (value: ViewerState) => void) {
			return binding ? binding.controller.subscribe(listener) : () => {};
		},
		on<K extends keyof ViewerEvents>(name: K, listener: (detail: ViewerEvents[K]) => void) {
			if (!binding) return () => {};
			let set = listeners.get(name);
			if (!set) listeners.set(name, (set = new Set()));
			set.add(listener as (detail: never) => void);
			return () => {
				set.delete(listener as (detail: never) => void);
			};
		},
		update,
		setTheme(theme: VisioThemeMode, colors?: VisioThemeColors | null) {
			update(colors === undefined ? { theme } : { theme, themeColors: colors });
		},
		setLocale: (locale: string) => update({ locale }),
		setEditable: (canEdit: boolean) => update({ canEdit }),
		setReadOnly: (readOnly: boolean) => update({ readOnly }),
		destroy() {
			const mounted = binding;
			if (!mounted) return;
			binding = undefined;
			listeners.clear();
			current = {};
			store.detach();
			mounted.destroy();
		},
	}) as VisioViewerInstance;
	// Object.assign would copy a getter's value once, so the live flag is defined separately.
	Object.defineProperty(instance, 'destroyed', { get: () => !binding, enumerable: true });
	current.onReady?.(instance);
	return instance;
}
