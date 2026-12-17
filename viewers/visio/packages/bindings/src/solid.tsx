import {
	createEffect,
	createSignal,
	mergeProps,
	onCleanup,
	type Accessor,
	type JSX,
} from 'solid-js';
import { escape, isServer, ssr, ssrHydrationKey, ssrStyle } from 'solid-js/web';
import { createBindingState, createSolidBinding } from 'ooxml-ui/bindings/solid';
import {
	mountFrameworkViewer,
	VIEWER_CONTRACT,
	VIEWER_HANDLE_OPTIONS,
	viewerOptions,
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
});

/** Native Solid host and ownership; all document work remains in the shared binding. */
export function VisioViewer(props: VisioViewerProps) {
	// On the server: the empty host with its attributes, which the browser claims while hydrating.
	if (isServer) return serverHost(props);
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
	let previousStyle: JSX.CSSProperties = {};
	createEffect(() => {
		// The kit owns `class`; the host's style and accessible name are this component's.
		previousStyle = applyHostStyle(host, props.style ?? {}, previousStyle);
		const label = props['aria-label'];
		if (label === undefined) host.removeAttribute('aria-label');
		else host.setAttribute('aria-label', label);
	});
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
function serverHost(props: VisioViewerProps): HTMLDivElement {
	// `escape(value, true)` is Solid's attribute escaping; its declaration omits the flag.
	const quote = escape as (value: string, attribute: boolean) => string;
	const attribute = (name: string, value: string | undefined) =>
		value ? ` ${name}="${quote(value, true)}"` : '';
	const style = props.style ? ssrStyle(props.style as Record<string, string>) : undefined;
	return ssr(
		['<div', '', '', '', '></div>'],
		ssrHydrationKey(),
		attribute('class', props.class),
		style ? ` style="${style}"` : '',
		attribute('aria-label', props['aria-label']),
	) as unknown as HTMLDivElement;
}
/** Solid's `style` prop semantics on the kit's host: kebab-case properties, removed when dropped. */
function applyHostStyle(
	host: HTMLElement,
	next: JSX.CSSProperties,
	previous: JSX.CSSProperties,
): JSX.CSSProperties {
	const values = next as Record<string, string | number | undefined>;
	for (const name of Object.keys(previous))
		if (values[name] === undefined) host.style.removeProperty(name);
	for (const [name, value] of Object.entries(values))
		if (value === undefined) host.style.removeProperty(name);
		else host.style.setProperty(name, String(value));
	return { ...next };
}
/**
 * Reactive viewer state as a Solid accessor for a handle accessor (for example a signal set by
 * `viewerRef`). Follows handle changes and cleans up with the owning scope.
 */
export function createVisioViewerState(
	handle: Accessor<ViewerHandle | undefined>,
): Accessor<ViewerState | null> {
	return createBindingState<ViewerState>(handle);
}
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
