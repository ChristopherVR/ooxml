import type { CSSProperties, RefObject } from 'react';
import { createReactBinding, useBindingState } from 'ooxml-ui/bindings/react';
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
	className?: string | undefined;
	style?: CSSProperties | undefined;
	'aria-label'?: string | undefined;
}
/** React owns only the host and lifecycle; the shared element owns all viewer behavior. */
export const VisioViewer = createReactBinding<
	VisioViewerProps,
	ViewerHandle,
	FrameworkViewerOptions,
	MountedViewer
>({
	displayName: 'VisioViewer',
	handle: VIEWER_CONTRACT.handle,
	handleOptions: VIEWER_HANDLE_OPTIONS,
	mount: mountFrameworkViewer,
	options: viewerOptions,
	// The contract's state (for useVisioViewerState) and `onReady(handle)` once mounted.
	contract: VIEWER_CONTRACT,
	host: (props) => ({
		className: props.className,
		style: props.style,
		'aria-label': props['aria-label'],
	}),
});
/**
 * Reactive viewer state (page, zoom, selection, search, edit and undo state) for the `ref`
 * given to `<VisioViewer>`, through React's external-store hook. `null` until mounted.
 */
export function useVisioViewerState(
	ref: RefObject<ViewerHandle | null | undefined>,
): ViewerState | null {
	// The shared kit's hook: the handle carries the contract's state store, which survives
	// remounts; the ref is read on every commit, so replacement and removal are followed.
	return useBindingState<ViewerState>(ref);
}
export type {
	ViewerState,
	ViewerHandle,
	ViewerCallbacks,
	ViewerOptions,
	ViewerEvents,
	VisioShapeSelection,
	CreateVsdxOptions,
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
