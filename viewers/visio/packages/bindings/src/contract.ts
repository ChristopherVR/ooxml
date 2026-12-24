// The Visio binding contract every framework adapter shares: the props, the standard lifecycle
// slots, the handle members and the reactive state of `<visio-viewer>`, and the one mapping from
// framework props to the browser binding's options. `common.ts` mounts with it.
import type { MountedViewer, VisioViewerElement } from 'ooxml-ui/visio';
import type { ViewerState } from 'ooxml-ui/visio';
import { pickProps, type BindingContract } from 'ooxml-ui/bindings';
import {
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
	| 'setLiveEnabled'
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
		setLiveEnabled: 'call',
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
