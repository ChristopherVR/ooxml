import {
	createEffect,
	createSignal,
	mergeProps,
	onCleanup,
	type Accessor,
	type JSX,
} from 'solid-js';
import { isServer } from 'solid-js/web';
import type { EditorAssistantOptions } from 'ooxml-ui/bindings/assistant';
import { createEditorAssistant } from 'ooxml-ui/bindings/assistant/solid';
import { createEditorCollaboration } from 'ooxml-ui/bindings/collaboration/solid';
import { withOfficeDefaults } from 'ooxml-ui/bindings/defaults/solid';
import type { VisioCollaborationOptions } from 'ooxml-ui/visio';
import {
	createBindingState,
	createSolidBinding,
	type SolidHostStyle,
} from 'ooxml-ui/bindings/solid';
import {
	mountFrameworkViewer,
	VIEWER_CONTRACT,
	VIEWER_HANDLE_OPTIONS,
	viewerOptions,
	VISIO_DEFAULT_RULES,
	type FrameworkViewerOptions,
	type MountedViewer,
	type ViewerHandle,
	type ViewerProps,
	type ViewerState,
} from './common';
export interface VisioViewerProps extends ViewerProps {
	class?: string | undefined;
	style?: JSX.CSSProperties | undefined;
	'aria-label'?: string | undefined;
	/** Receives the handle once mounted, and `undefined` on unmount or when replaced. */
	viewerRef?: ((handle: ViewerHandle | undefined) => void) | undefined;
}
type BaseProps = VisioViewerProps & { bindingRef: (handle: ViewerHandle) => void };

/**
 * The kit's Solid component: host `<div>`, reactive options, one handle and the contract's state
 * store for the component's life. `viewerRef` keeps its release semantics in the wrapper below.
 */
const BaseViewer = createSolidBinding<
	BaseProps,
	ViewerHandle,
	FrameworkViewerOptions,
	MountedViewer
>({
	handle: VIEWER_CONTRACT.handle,
	handleOptions: VIEWER_HANDLE_OPTIONS,
	mount: mountFrameworkViewer,
	options: viewerOptions,
	ref: 'bindingRef',
	contract: VIEWER_CONTRACT,
	// The kit owns the host: its class, style and accessible name, escaped on the server.
	host: (props) => ({
		style: props.style as SolidHostStyle | undefined,
		attributes: { 'aria-label': props['aria-label'] },
	}),
});

function Viewer(props: VisioViewerProps) {
	// On the server the kit renders the empty host with its attributes, which the browser claims
	// while hydrating; there is no handle to hand over.
	if (isServer) return BaseViewer(props as BaseProps);
	const [handle, setHandle] = createSignal<ViewerHandle>();
	let releasedRef: VisioViewerProps['viewerRef'];
	// Registered before the kit's own cleanup, so it runs after the binding is destroyed: a ref
	// callback that throws cannot keep the viewer alive.
	onCleanup(() => {
		const release = releasedRef;
		releasedRef = undefined;
		setHandle(undefined);
		release?.(undefined);
	});
	const host = BaseViewer(
		mergeProps(props, { bindingRef: (value: ViewerHandle) => setHandle(() => value) }),
	);
	createEffect(() => {
		const mounted = handle();
		const callback = props.viewerRef;
		if (!mounted || callback === releasedRef) return;
		const previous = releasedRef;
		releasedRef = callback;
		try {
			previous?.(undefined);
		} finally {
			callback?.(mounted);
		}
	});
	return host;
}
/**
 * Native Solid host and ownership; all document work remains in the shared binding. Below an
 * `OfficeDefaultsProvider`, `theme`, `themeColors` and `locale` default to the provider's.
 */
export const VisioViewer = withOfficeDefaults(Viewer, VISIO_DEFAULT_RULES);
/**
 * Reactive viewer state as a Solid accessor for a handle accessor (for example a signal set by
 * `viewerRef`). Follows handle changes and cleans up with the owning scope.
 */
export function createVisioViewerState(
	handle: Accessor<ViewerHandle | undefined>,
): Accessor<ViewerState | null> {
	return createBindingState<ViewerState>(handle);
}
/**
 * Collaboration of the viewer a handle accessor holds, for a host's own Share button and people
 * list: a `state` accessor (`status`, `owner`, `peers`, `error`...) with `join`, `leave` and
 * `reconnect`. The `collaboration` prop wins over `join`, a remounted viewer joins its room again,
 * and disposing the calling component does not leave the room.
 */
export function createVisioCollaboration(handle: Accessor<ViewerHandle | undefined>) {
	return createEditorCollaboration<VisioCollaborationOptions>(handle);
}
/**
 * Bring your own assistant for the viewer a handle accessor holds: `describe` lists the Visio tools
 * for your model, `call` runs one, and each edit waits in `state().pending` until `approve` or
 * `reject`. It makes no network request. An approved edit loads the drawing again, so undo history
 * is lost. `options` may read signals. Disposing the calling component rejects what is pending.
 */
export function createVisioAssistant(
	handle: Accessor<ViewerHandle | undefined>,
	options?: Accessor<EditorAssistantOptions>,
) {
	return createEditorAssistant('visio', handle, options);
}
export { createAssistantBridgeState } from 'ooxml-ui/bindings/assistant/solid';
export { OfficeDefaultsProvider, useOfficeDefaults } from 'ooxml-ui/bindings/defaults/solid';
export * from './features';
export type {
	ViewerState,
	ViewerHandle,
	ViewerCallbacks,
	ViewerOptions,
	ViewerEvents,
	VisioShapeSelection,
	ViewerEditState,
	VsdxExportResult,
	RibbonAddInCommand,
	RibbonAddInGroup,
	RibbonAddInTab,
	FontUrlSource,
	HostFont,
	HostFontsOption,
	ViewerLifecycleCallbacks,
	VisioViewerMode,
	VisioThemeMode,
	VisioThemeColors,
} from './common';
