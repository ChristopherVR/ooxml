import type { CSSProperties, RefObject } from 'react';
import type { EditorAssistantOptions } from 'ooxml-ui/bindings/assistant';
import { useEditorAssistant } from 'ooxml-ui/bindings/assistant/react';
import { useEditorCollaboration } from 'ooxml-ui/bindings/collaboration/react';
import { withOfficeDefaults } from 'ooxml-ui/bindings/defaults/react';
import { createReactBinding, useBindingState } from 'ooxml-ui/bindings/react';
import type { VisioCollaborationOptions } from 'ooxml-ui/visio';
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
	className?: string | undefined;
	style?: CSSProperties | undefined;
	'aria-label'?: string | undefined;
}
/**
 * React owns only the host and lifecycle; the shared element owns all viewer behavior. Below an
 * `OfficeDefaultsProvider`, `theme`, `themeColors` and `locale` default to the provider's.
 */
export const VisioViewer = withOfficeDefaults(
	createReactBinding<VisioViewerProps, ViewerHandle, FrameworkViewerOptions, MountedViewer>({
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
	}),
	VISIO_DEFAULT_RULES,
);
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
/**
 * Collaboration of the viewer behind `ref`, for a host's own Share button and people list: the
 * state (`status`, `owner`, `peers`, `error`...) with `join`, `leave` and `reconnect`. The
 * `collaboration` prop wins over `join`, a remounted viewer joins its room again, and unmounting
 * the calling component does not leave the room. Pass the ref itself, not `ref.current`.
 */
export function useVisioCollaboration(ref: RefObject<ViewerHandle | null | undefined>) {
	return useEditorCollaboration<VisioCollaborationOptions>(ref);
}
/**
 * Bring your own assistant for the viewer behind `ref`: `describe` lists the Visio tools for your
 * model, `call` runs one, and each edit waits in `pending` until `approve` or `reject`. It makes no
 * network request. An approved edit loads the drawing again, so undo history is lost. Unmounting
 * the calling component rejects what is pending.
 */
export function useVisioAssistant(
	ref: RefObject<ViewerHandle | null | undefined>,
	options?: EditorAssistantOptions,
) {
	return useEditorAssistant('visio', ref, options);
}
export { useAssistantBridge } from 'ooxml-ui/bindings/assistant/react';
export { OfficeDefaultsProvider, useOfficeDefaults } from 'ooxml-ui/bindings/defaults/react';
export * from './features';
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
