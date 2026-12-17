import type { PropType, Ref, ShallowRef } from 'vue';
import { defineVueBinding, useBindingState } from 'ooxml-ui/bindings/vue';
import {
	eventKeys,
	mountFrameworkViewer,
	VIEWER_CONTRACT,
	VIEWER_HANDLE_OPTIONS,
	withEventEmitter,
	type ViewerCallbacks,
	type ViewerHandle,
	type ViewerProperties,
	type ViewerProps,
	type ViewerState,
} from './common';
/** Vue props and emitted event names are checked against the shared contract. */
export const VisioViewer = defineVueBinding({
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
});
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
