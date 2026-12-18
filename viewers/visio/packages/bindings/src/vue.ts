import type { MaybeRefOrGetter, PropType, Ref, ShallowRef } from 'vue';
import type { EditorAssistantOptions } from 'ooxml-ui/bindings/assistant';
import { useEditorAssistant } from 'ooxml-ui/bindings/assistant/vue';
import { useEditorCollaboration } from 'ooxml-ui/bindings/collaboration/vue';
import { withOfficeDefaults } from 'ooxml-ui/bindings/defaults/vue';
import { defineVueBinding, useBindingState } from 'ooxml-ui/bindings/vue';
import type { VisioCollaborationOptions } from 'ooxml-ui/visio';
import {
	eventKeys,
	mountFrameworkViewer,
	VIEWER_CONTRACT,
	VIEWER_HANDLE_OPTIONS,
	VISIO_DEFAULT_RULES,
	withEventEmitter,
	type ViewerCallbacks,
	type ViewerHandle,
	type ViewerProperties,
	type ViewerProps,
	type ViewerState,
} from './common';
/**
 * Vue props and emitted event names are checked against the shared contract. Below an
 * `OfficeDefaultsProvider`, `theme`, `themeColors` and `locale` default to the provider's.
 */
export const VisioViewer = withOfficeDefaults(
	defineVueBinding({
		name: 'VisioViewer',
		props: {
			canEdit: { type: Boolean, default: undefined },
			readOnly: { type: Boolean, default: undefined },
			locale: { type: String, default: undefined },
			document: { type: Object as PropType<ViewerProperties['document']>, default: undefined },
			pageIndex: { type: Number, default: undefined },
			zoom: { type: Number, default: undefined },
			showToolbar: { type: Boolean, default: undefined },
			ribbonAddIns: {
				type: Array as unknown as PropType<ViewerProperties['ribbonAddIns']>,
				default: undefined,
			},
			collaboration: {
				type: Object as PropType<ViewerProperties['collaboration']>,
				default: undefined,
			},
			storage: {
				type: Object as PropType<ViewerProperties['storage']>,
				default: undefined,
			},
			fileProviders: {
				type: Array as PropType<ViewerProperties['fileProviders']>,
				default: undefined,
			},
			customization: {
				type: Object as PropType<ViewerProperties['customization']>,
				default: undefined,
			},
			fonts: {
				type: Array as unknown as PropType<ViewerProperties['fonts']>,
				default: undefined,
			},
			theme: { type: String as PropType<ViewerProperties['theme']>, default: undefined },
			themeColors: {
				type: Object as PropType<ViewerProperties['themeColors']>,
				default: undefined,
			},
			limits: Object as PropType<ViewerProperties['limits']>,
			events: Object as PropType<ViewerCallbacks>,
		} satisfies Record<keyof ViewerProperties | 'events', unknown>,
		contract: VIEWER_CONTRACT,
		// Events arrive through the shared callback map, so a host callback can still cancel one.
		// Vue's own listeners are the lifecycle slots (`@dirty-change` is `onDirtyChange`), so only
		// `ready` is added: emitted once mounted with the handle.
		emits: [...eventKeys, 'ready'],
		options: (props, emit) => ({
			...withEventEmitter(props as ViewerProps, (name, value) => emit(name, value)),
			onReady: (handle: ViewerHandle) => emit('ready', handle),
		}),
		handle: VIEWER_CONTRACT.handle,
		handleOptions: VIEWER_HANDLE_OPTIONS,
		mount: mountFrameworkViewer,
	}),
	VISIO_DEFAULT_RULES,
);
/**
 * Composable: reactive viewer state for a template ref to `<VisioViewer>`. The returned
 * shallow ref is `null` until the viewer mounts and follows remounts of the ref.
 */
export function useVisioViewerState(
	viewer: Ref<ViewerHandle | null | undefined>,
): Readonly<ShallowRef<ViewerState | null>> {
	// The shared kit's composable: the exposed handle carries the contract's state store.
	return useBindingState<ViewerState>(viewer);
}
/**
 * Composable: collaboration of the viewer behind a template ref, for a host's own Share button and
 * people list. A readonly `state` ref (`status`, `owner`, `peers`, `error`...) with `join`, `leave`
 * and `reconnect`. The `collaboration` prop wins over `join`, a remounted viewer joins its room
 * again, and unmounting the calling component does not leave the room.
 */
export function useVisioCollaboration(viewer: Ref<ViewerHandle | null | undefined>) {
	return useEditorCollaboration<VisioCollaborationOptions>(viewer);
}
/**
 * Composable: bring your own assistant for the viewer behind a template ref. `describe` lists the
 * Visio tools for your model, `call` runs one, and each edit waits in `state.value.pending` until
 * `approve` or `reject`. It makes no network request. An approved edit loads the drawing again, so
 * undo history is lost. The end of the calling scope rejects what is pending.
 */
export function useVisioAssistant(
	viewer: Ref<ViewerHandle | null | undefined>,
	options?: MaybeRefOrGetter<EditorAssistantOptions>,
) {
	return useEditorAssistant('visio', viewer, options);
}
export { useAssistantBridge } from 'ooxml-ui/bindings/assistant/vue';
export {
	OfficeDefaultsProvider,
	provideOfficeDefaults,
	useOfficeDefaults,
} from 'ooxml-ui/bindings/defaults/vue';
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
	VisioViewerMode,
	VisioThemeMode,
	VisioThemeColors,
} from './common';
