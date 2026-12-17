import { mountViewer, type MountedViewer, type VisioViewerElement } from 'ooxml-ui/visio';
import type { ViewerState } from 'ooxml-ui/visio';
import {
	deferredHandle,
	listenLifecycle,
	pickProps,
	sameHostFonts,
	stateOf,
	type BindingContract,
	type StateStore,
} from 'ooxml-ui/bindings';
import {
	eventKeys,
	propertyKeys,
	type ViewerCallbacks,
	type ViewerEvents,
	type ViewerOptions,
	type ViewerProperties,
	type VisioShapeSelection,
	type VisioViewerMode,
} from 'ooxml-ui/visio';

/**
 * The standard lifecycle callbacks every product's bindings offer under the same names (the
 * `lifecycle` map of `VIEWER_CONTRACT`). Each is called after the matching `events` callback.
 */
export interface ViewerLifecycleCallbacks {
	/** The viewer is mounted and its handle works (called once per mount). */
	onReady?: ((handle: ViewerHandle) => void) | undefined;
	onLoad?: ((document: ViewerEvents['document-load']) => void) | undefined;
	onError?: ((error: Error) => void) | undefined;
	onDirtyChange?: ((dirty: boolean) => void) | undefined;
	onModeChange?: ((mode: VisioViewerMode) => void) | undefined;
	onZoomChange?: ((zoom: number) => void) | undefined;
	onSelectionChange?: ((selection: readonly VisioShapeSelection[]) => void) | undefined;
}
export const LIFECYCLE_CALLBACKS = [
	'onReady',
	'onLoad',
	'onError',
	'onDirtyChange',
	'onModeChange',
	'onZoomChange',
	'onSelectionChange',
] as const satisfies readonly (keyof ViewerLifecycleCallbacks)[];

/** Framework props permit undefined; omitted values preserve the shared binding's state. */
export type ViewerProps = { [K in keyof ViewerProperties]?: ViewerProperties[K] | undefined } & {
	events?: ViewerCallbacks | undefined;
} & ViewerLifecycleCallbacks;
/** What the framework adapters hand `mountFrameworkViewer`: properties, events and slots. */
export type FrameworkViewerOptions = ViewerOptions & ViewerLifecycleCallbacks;
export type ViewerHandle = Pick<
	MountedViewer,
	| 'element'
	| 'controller'
	| 'load'
	| 'createBlankDrawing'
	| 'openCloudFile'
	| 'applyEdits'
	| 'selectShapes'
	| 'selectAll'
	| 'clearSelection'
	| 'duplicateSelection'
	| 'copySelection'
	| 'cutSelection'
	| 'pasteSelection'
	| 'replacePlainText'
	| 'undo'
	| 'redo'
	| 'cancelEdit'
	| 'exportVsdx'
	| 'saveDrawing'
	| 'fit'
	| 'setLayerVisibility'
	| 'resetLayerVisibility'
	| 'exportSvg'
	| 'createPrintSnapshot'
>;

/**
 * The Visio binding contract. `mountViewer` (ooxml-ui/visio) forwards properties and events itself,
 * so every property is `manual` here: `mountFrameworkViewer` sends them as revision-aware patches.
 * Events reach native outputs through the `events` callback map (`withEventEmitter`).
 */
export const VIEWER_CONTRACT: BindingContract<
	VisioViewerElement,
	ViewerProperties,
	ViewerHandle,
	never,
	string,
	ViewerState
> = {
	props: Object.fromEntries(
		propertyKeys.map((key) => [key, { forward: 'manual' }]),
	) as BindingContract<VisioViewerElement, ViewerProperties>['props'],
	events: {},
	/**
	 * The controller's own state is the reactive snapshot: it is immutable and replaced on every
	 * change, so identity is the comparison, and the controller's `subscribe` is the change source.
	 */
	state: {
		read: (element) => element.controller.state,
		subscribe: (element, onChange) => element.controller.subscribe(() => onChange()),
		same: Object.is,
	},
	lifecycle: {
		onReady: 'mount',
		onLoad: 'document-load',
		onError: 'document-error',
		onDirtyChange: 'dirty-change',
		onModeChange: 'mode-change',
		onZoomChange: 'zoom-change',
		onSelectionChange: 'selection-change',
	},
	handle: {
		element: 'get',
		controller: 'get',
		load: 'async',
		createBlankDrawing: 'async',
		openCloudFile: 'async',
		applyEdits: 'async',
		selectShapes: 'call',
		selectAll: 'call',
		clearSelection: 'call',
		duplicateSelection: 'async',
		copySelection: 'async',
		cutSelection: 'async',
		pasteSelection: 'async',
		replacePlainText: 'async',
		undo: 'async',
		redo: 'async',
		cancelEdit: 'call',
		exportVsdx: 'call',
		saveDrawing: 'async',
		fit: 'call',
		setLayerVisibility: 'call',
		resetLayerVisibility: 'call',
		exportSvg: 'call',
		createPrintSnapshot: 'call',
	},
};
/** The error every lazy handle member throws before mount and after unmount. */
export const VIEWER_HANDLE_OPTIONS = { message: 'The viewer is not mounted.' } as const;

/** One mapping for every property, event and lifecycle slot, shared by every framework adapter. */
export function viewerOptions(props: ViewerProps): FrameworkViewerOptions {
	const options: FrameworkViewerOptions = {
		events: props.events ?? {},
		...pickProps<ViewerOptions>(VIEWER_CONTRACT, props, true),
	};
	for (const slot of LIFECYCLE_CALLBACKS)
		if (props[slot] !== undefined) Object.assign(options, { [slot]: props[slot] });
	return options;
}

/**
 * Native props are snapshots, while the browser binding accepts explicit patches. Forward only
 * changed properties so a callback/class update cannot undo an imperative load or user zoom.
 */
export function mountFrameworkViewer(
	container: HTMLElement,
	initial: FrameworkViewerOptions,
): MountedViewer {
	const binding = mountViewer(container, initial);
	let previous: FrameworkViewerOptions = { ...initial };
	// The standard slots (`onDirtyChange`...) read the latest options at event time. `onReady` is
	// called by the binding controller once mounted, with its handle.
	let latest: FrameworkViewerOptions = previous;
	const unlisten = listenLifecycle(binding.element, VIEWER_CONTRACT, () => latest);
	let destroyed = false;
	let updateRevision = 0;
	const activePatches = new Set<ViewerOptions>();
	return {
		...binding,
		update(next) {
			if (destroyed) throw new Error('The viewer has been destroyed.');
			const revision = ++updateRevision;
			const snapshot: FrameworkViewerOptions = { ...next };
			latest = snapshot;
			const patch: ViewerOptions = { events: snapshot.events ?? {} };
			for (const key of propertyKeys) {
				const touchedByOlderCall = [...activePatches].some((active) => key in active);
				// A new array of the same font files (a re-render) is no change.
				const changed =
					key === 'fonts'
						? !sameHostFonts(snapshot.fonts, previous.fonts)
						: snapshot[key] !== previous[key];
				if ((snapshot[key] !== undefined || key === 'limits') && (changed || touchedByOlderCall))
					Object.assign(patch, { [key]: snapshot[key] });
			}
			// A host that stops passing readOnly is no longer restricting: reset it, as false would.
			if (snapshot.readOnly === undefined && previous.readOnly !== undefined)
				Object.assign(patch, { readOnly: false });
			// Likewise a host that drops its theme returns the viewer to the page's theme.
			if (snapshot.theme === undefined && previous.theme !== undefined)
				Object.assign(patch, { theme: 'auto' });
			if (snapshot.themeColors === undefined && previous.themeColors !== undefined)
				Object.assign(patch, { themeColors: null });
			// Nested updates compare against committed inputs, never an older patch's pending values.
			// They must also restore unchanged inputs touched by an older call still in progress.
			// A failed or superseded call leaves the latest successful snapshot intact.
			activePatches.add(patch);
			try {
				binding.update(patch);
			} finally {
				activePatches.delete(patch);
			}
			if (!destroyed && revision === updateRevision) previous = snapshot;
		},
		destroy() {
			if (destroyed) return;
			destroyed = true;
			previous = {};
			latest = {};
			unlisten();
			binding.destroy();
		},
	};
}

/** Lazy imperative methods reject both before mount and after unmount. */
export function viewerHandle(current: () => MountedViewer | undefined): ViewerHandle {
	return deferredHandle(VIEWER_CONTRACT.handle, current, VIEWER_HANDLE_OPTIONS);
}

/**
 * Framework-neutral view of the controller's state for native hooks, composables, signals and
 * stores: the shared kit's state store. `current` returns a handle; a binding's handle carries the
 * contract's store (`stateOf`), and a plain object with a `controller` is read directly. Before
 * mount and after unmount the snapshot is `null` and subscribing is a no-op the binding repeats.
 */
export type ViewerStateSource = StateStore<ViewerState>;
export function viewerStateSource(
	current: () => Pick<ViewerHandle, 'controller'> | null | undefined,
): ViewerStateSource {
	const handle = () => {
		try {
			return current();
		} catch {
			return undefined;
		}
	};
	const controller = () => {
		try {
			return handle()?.controller;
		} catch {
			// Lazy handles throw before mount and after unmount; that is "no state yet".
			return undefined;
		}
	};
	return {
		subscribe(onChange) {
			const store = stateOf<ViewerState>(handle());
			if (store) return store.subscribe(onChange);
			return controller()?.subscribe(() => onChange()) ?? (() => {});
		},
		getSnapshot() {
			const store = stateOf<ViewerState>(handle());
			return store ? store.getSnapshot() : (controller()?.state ?? null);
		},
	};
}

/** Native framework emits and callback-map props share one complete event inventory. */
export function withEventEmitter(
	props: ViewerProps,
	emit: (name: keyof ViewerCallbacks, value: unknown) => void,
): ViewerOptions {
	const options = viewerOptions(props);
	const callbacks: ViewerCallbacks = {};
	for (const name of eventKeys) {
		Object.assign(callbacks, {
			// The host's own callback decides a cancelable event: `false` cancels it.
			[name]: (value: unknown) => {
				try {
					return (props.events?.[name] as ((value: unknown) => unknown) | undefined)?.(value);
				} finally {
					emit(name, value);
				}
			},
		});
	}
	return { ...options, events: callbacks };
}
export { mountViewer };
export type { MountedViewer, ViewerCallbacks, ViewerOptions, ViewerProperties };
export { eventKeys, propertyKeys };
export type { ViewerEvents, VsdxSource } from 'ooxml-ui/visio';
export type { FontUrlSource, HostFont, HostFontsOption } from 'ooxml-ui/visio';
export type { VisioShapeSelection } from 'ooxml-ui/visio';
export type { VisioViewerMode, VisioThemeMode, VisioThemeColors } from 'ooxml-ui/visio';
export type {
	DiagramActions,
	DiagramActionId,
	DiagramActionState,
	DiagramActionFailureCode,
} from 'ooxml-ui/visio';
export { ViewerController, type ViewerState } from 'ooxml-ui/visio';
export type { SvgExportOptions, SvgExportResult } from 'ooxml-ui/visio';
export type {
	CurrentPagePrintSnapshotOptions,
	PrintSnapshot,
	PrintSnapshotPage,
	PrintSnapshotOptions,
	PrintSnapshotLimits,
	PrintSnapshotUsage,
} from 'ooxml-ui/visio';

export type { ViewerEditState, VsdxExportResult } from 'ooxml-ui/visio';
export type {
	OfficeRibbonAddInEvent,
	RibbonAddInCommand,
	RibbonAddInGroup,
	RibbonAddInTab,
} from 'ooxml-ui/visio';

export type { VisioEdit, VisioGeometryEdit, CreateVsdxOptions } from 'ooxml-core/visio';
