import type { MaybeRefOrGetter, PropType, Ref, ShallowRef } from 'vue';
import type { ImageProvider, Workbook, XlsxLoadLimits } from '@christophervr/xlsx-core';
import type { CloudFileProvider, DocumentStorage } from 'ooxml-core/embedding';
import type { GoogleFontsOption } from 'ooxml-core/text';
import type {
	EditorThemeMode,
	RibbonAddInTab,
	XlsxCollaborationOptions,
	XlsxThemeColors,
	ExcelCustomization,
	HostFontsOption,
} from 'xlsx-web-component';
import type { EditorAssistantOptions } from 'ooxml-ui/bindings/assistant';
import { useEditorAssistant } from 'ooxml-ui/bindings/assistant/vue';
import { useEditorCollaboration } from 'ooxml-ui/bindings/collaboration/vue';
import { withOfficeDefaults } from 'ooxml-ui/bindings/defaults/vue';
import { defineVueBinding, useBindingState } from 'ooxml-ui/bindings/vue';
import {
	EDITOR_CONTRACT,
	mountEditor,
	type EditorPropKey,
	type SpreadsheetEditorState,
} from './index';

/**
 * Theme, colours and locale for every Office editor below, whatever its product; a prop on the
 * editor wins. `provideOfficeDefaults` is the composable form and `useOfficeDefaults` reads them.
 */
export {
	OfficeDefaultsProvider,
	provideOfficeDefaults,
	useOfficeDefaults,
} from 'ooxml-ui/bindings/defaults/vue';
/** The state of a bridge shared by several editors, for a chat panel that holds no editor. */
export { useAssistantBridge } from 'ooxml-ui/bindings/assistant/vue';

/**
 * Kebab-case emits for every editor event plus `ready`, `v-model:readOnly` (the host's switch,
 * never a role lock) and the handle on the template ref, all generated from `EDITOR_CONTRACT`.
 */
export const SpreadsheetEditor = withOfficeDefaults(
	defineVueBinding({
		name: 'SpreadsheetEditor',
		props: {
			workbook: Object as PropType<Workbook>,
			bytes: Object as PropType<Uint8Array | ArrayBuffer>,
			src: String,
			fileName: String,
			readOnly: Boolean,
			locale: String,
			theme: String as PropType<EditorThemeMode>,
			authorName: String,
			validateReplace: Boolean,
			showToolbar: { type: Boolean, default: true },
			showFormulaBar: { type: Boolean, default: true },
			hiddenActions: Array as PropType<readonly string[]>,
			ribbonAddIns: Array as unknown as PropType<readonly RibbonAddInTab[]>,
			themeColors: Object as PropType<XlsxThemeColors>,
			collaboration: Object as PropType<XlsxCollaborationOptions | null>,
			storage: Object as PropType<DocumentStorage | null>,
			imageProvider: Object as PropType<ImageProvider>,
			fileProviders: Array as PropType<readonly CloudFileProvider[] | null>,
			// `false` or `{ baseUrl }`. No runtime type: Vue casts an absent Boolean prop to `false`,
			// which would turn font downloads off instead of leaving the choice to the reader.
			googleFonts: null as unknown as PropType<GoogleFontsOption | null>,
			fonts: Array as PropType<HostFontsOption>,
			limits: Object as PropType<XlsxLoadLimits>,
			customization: Object as PropType<ExcelCustomization | null>,
		} satisfies Record<EditorPropKey, unknown>,
		contract: EDITOR_CONTRACT,
		callbacks: { ready: 'onReady' },
		handle: EDITOR_CONTRACT.handle,
		mount: mountEditor,
	}),
);

/**
 * Composable: the editor's state through a template ref to `SpreadsheetEditor`, as a readonly
 * `shallowRef` (`null` before mount and after unmount). Call it in `setup`.
 */
export function useSpreadsheetEditorState(
	editor: Ref<unknown>,
): Readonly<ShallowRef<SpreadsheetEditorState | null>> {
	return useBindingState<SpreadsheetEditorState>(editor);
}

/**
 * Composable: collaboration for the host's own Share button, status and people list. Returns a
 * readonly `state` ref for the editor behind a template ref, with `join`, `leave` and `reconnect`.
 * `join` waits for the editor, a remounted editor joins again, and the end of the calling scope
 * does not leave the room. The `collaboration` prop wins over `join`.
 */
export const useExcelCollaboration = (editor: Ref<unknown>) =>
	useEditorCollaboration<XlsxCollaborationOptions>(editor);

/**
 * Composable: bring your own assistant for the editor behind a template ref. Send `describe()` to
 * your model, hand its tool calls to `call()` and show `state.value.pending` for a person to
 * `approve` or `reject`. Pass the options as a ref or getter to change them live. The end of the
 * calling scope rejects what is pending. An approved edit opens the changed workbook, so undo
 * history and selection are lost.
 */
export const useExcelAssistant = (
	editor: Ref<unknown>,
	options?: MaybeRefOrGetter<EditorAssistantOptions>,
) => useEditorAssistant('xlsx', editor, options);
