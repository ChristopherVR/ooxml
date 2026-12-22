import type { MaybeRefOrGetter, PropType, Ref } from 'vue';
import type { ClockFieldDefaults, DocumentModel, DocxLoadLimits } from 'docx-core';
import type { CloudFileProvider, DocumentStorage } from 'ooxml-core/embedding';
import type { signature } from 'ooxml-core/opc';
type PackageSigner = signature.PackageSigner;
import type {
	DocxCollaborationOptions,
	DocxDecoration,
	DocxFieldShading,
	ReadAloudOptions,
	ReviewDisplayMode,
	EditorTheme,
	EditorThemeMode,
	HostFontsOption,
	RibbonActionInput,
	RibbonAddInTab,
	WordCustomization,
	OnlineVideoSearchProvider,
	WordBuildingBlocksStore,
	WordFieldFileSource,
} from 'docx-web-component';
import type { EditorAssistantOptions } from 'ooxml-ui/bindings/assistant';
import { useEditorAssistant } from 'ooxml-ui/bindings/assistant/vue';
import { useEditorCollaboration } from 'ooxml-ui/bindings/collaboration/vue';
import { withOfficeDefaults } from 'ooxml-ui/bindings/defaults/vue';
import { defineVueBinding, useBindingState } from 'ooxml-ui/bindings/vue';
import {
	EDITOR_CONTRACT,
	mountEditorBinding,
	type EditorHandle,
	type EditorPropKey,
	type WordEditorState,
} from './index';

export {
	OfficeDefaultsProvider,
	provideOfficeDefaults,
	useOfficeDefaults,
} from 'ooxml-ui/bindings/defaults/vue';
export { useAssistantBridge } from 'ooxml-ui/bindings/assistant/vue';

/**
 * Kebab-case emits for every editor event, `v-model:readOnly` (the host's switch, never a role
 * lock) and the handle on the template ref, all generated from `EDITOR_CONTRACT`. Below an
 * `OfficeDefaultsProvider` the theme, colours and locale it leaves out come from there.
 */
export const WordEditor = withOfficeDefaults(
	defineVueBinding({
		name: 'WordEditor',
		props: {
			documentModel: Object as PropType<DocumentModel>,
			readOnly: Boolean,
			fileName: String,
			reviewAuthor: String,
			reviewDisplay: String as PropType<ReviewDisplayMode>,
			themeColors: Object as PropType<Partial<EditorTheme>>,
			locale: String,
			theme: String as PropType<EditorThemeMode>,
			showThumbnails: Boolean,
			atomicFields: Boolean,
			highlightEditableControls: Boolean,
			contentLockAllowsFormatting: Boolean,
			fieldShading: String as PropType<DocxFieldShading>,
			decorations: Array as PropType<readonly DocxDecoration[]>,
			readAloud: Object as PropType<ReadAloudOptions | null>,
			showToolbar: { type: Boolean, default: true },
			hiddenActions: Array as PropType<readonly RibbonActionInput[]>,
			ribbonAddIns: Array as unknown as PropType<readonly RibbonAddInTab[]>,
			collaboration: Object as PropType<DocxCollaborationOptions | null>,
			storage: Object as PropType<DocumentStorage | null>,
			fileProviders: Array as unknown as PropType<readonly CloudFileProvider[] | null>,
			onlineVideoHosts: Array as unknown as PropType<readonly string[] | null>,
			onlineVideoSearch: Object as PropType<OnlineVideoSearchProvider | null>,
			buildingBlocksStore: Object as PropType<WordBuildingBlocksStore | null>,
			fieldFileSource: Function as PropType<WordFieldFileSource | null>,
			documentSigner: Object as PropType<PackageSigner | null>,
			fonts: Array as PropType<HostFontsOption>,
			clockDefaults: Object as PropType<ClockFieldDefaults>,
			limits: Object as PropType<DocxLoadLimits>,
			customization: Object as PropType<WordCustomization | null>,
		} satisfies Record<EditorPropKey, unknown>,
		contract: EDITOR_CONTRACT,
		handle: EDITOR_CONTRACT.handle,
		mount: mountEditorBinding,
	}),
);

/**
 * Composable: the editor's reactive state through a template ref to `WordEditor`, a readonly
 * `shallowRef` that is `null` before mount and after unmount.
 */
export function useWordEditorState(editor: Ref<EditorHandle | null | undefined>) {
	return useBindingState<WordEditorState>(editor);
}

/**
 * Composable: collaboration through a template ref to `WordEditor`. `state` is a readonly ref
 * (`status`, `peers`, `owner`, `error`...) beside `join({ roomId })`, `leave()` and `reconnect()`. The
 * `collaboration` prop wins over `join`. A remounted editor joins its room again; unmounting the
 * component that calls this does not leave it.
 */
export function useWordCollaboration(editor: Ref<EditorHandle | null | undefined>) {
	return useEditorCollaboration<DocxCollaborationOptions>(editor);
}

/**
 * Composable: bring your own assistant, through a template ref to `WordEditor`. Hand `describe()` to
 * your model and its tool calls to `call()`, and show `state.value.pending` for a person to `approve`
 * or `reject`. The document is unchanged until then. An approved edit loads the changed document,
 * so the undo history is lost; an editor in a live room refuses edits. Pass the options as a ref or
 * getter to change them live. The end of the calling scope rejects what is pending.
 */
export function useWordAssistant(
	editor: Ref<EditorHandle | null | undefined>,
	options?: MaybeRefOrGetter<EditorAssistantOptions>,
) {
	return useEditorAssistant('docx', editor, options);
}
