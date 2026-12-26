<script setup lang="ts">
import { buildOleEditDialogDescriptor, createOleContentController } from 'ooxml-ui/pptx';
/**
 * "Edit content" dialog for an embedded OLE object: a spreadsheet grid,
 * document paragraph list, or nested-deck slide title list depending on
 * the payload kind (`buildOleEditDialogDescriptor`), plus a Replace File
 * action always available regardless of kind.
 *
 * Vue port of React's `OleEditorDialog.tsx`. The shared
 * `createOleContentController` loads the codecs when the dialog opens and
 * writes each edit back, through the same `update` patch event every other
 * inspector field already emits, so undo/history/collaboration sync works
 * exactly like a typed-field edit.
 */
import type { OlePptxElement, PptxElement } from 'pptx-viewer-core';
import { computed, onUnmounted, useTemplateRef, watch } from 'vue';
import { useI18n } from 'vue-i18n';

import { useController } from '../composables/useController';
import DialogFooter from './DialogFooter.vue';
import ModalDialog from './ModalDialog.vue';
import OleDeckEditor from './OleDeckEditor.vue';
import OleDocumentEditor from './OleDocumentEditor.vue';
import OleSheetGridEditor from './OleSheetGridEditor.vue';

const props = defineProps<{
	/** Whether the dialog is open. */
	open: boolean;
	/** The OLE element being edited. */
	element: OlePptxElement;
}>();

const emit = defineEmits<{
	(e: 'update', patch: Partial<PptxElement>): void;
	(e: 'close'): void;
}>();

const { t } = useI18n();

const descriptor = computed(() => buildOleEditDialogDescriptor(props.element));

const controller = createOleContentController();
const state = useController(controller);
const fileInput = useTemplateRef<HTMLInputElement>('fileInput');

function close(): void {
	emit('close');
}

watch(
	[() => props.open, () => props.element],
	([isOpen, element]) => {
		if (isOpen) {
			controller.open(element, (patch) => emit('update', patch as Partial<PptxElement>));
		} else {
			controller.close();
		}
	},
	{ immediate: true },
);
onUnmounted(() => controller.close());

async function handleReplaceFile(file: File): Promise<void> {
	if (await controller.replaceFile(file)) {
		close();
	}
}

function onFileChange(event: Event): void {
	const input = event.target as HTMLInputElement;
	const file = input.files?.[0];
	// The same file can be chosen again after a failure.
	input.value = '';
	if (file) {
		void handleReplaceFile(file);
	}
}
</script>

<template>
	<ModalDialog :open="props.open" :title="t(descriptor.titleKey)" @close="close">
		<div class="flex w-[min(90vw,520px)] flex-col gap-3 text-sm">
			<p v-if="descriptor.contentTab && state.loading" class="text-xs text-muted-foreground">
				{{ t('pptx.ole.editDialog.loading') }}
			</p>
			<p v-if="state.errorKey" role="alert" class="text-xs text-destructive">
				{{ t(state.errorKey) }}
			</p>

			<OleSheetGridEditor
				v-if="state.content?.kind === 'sheet'"
				:key="state.content.revision"
				:grid="state.content.grid"
				@cell-edit="controller.editCell"
			/>
			<OleDocumentEditor
				v-else-if="state.content?.kind === 'document'"
				:key="state.content.revision"
				:paragraphs="state.content.paragraphs"
				@edit="controller.editParagraph"
			/>
			<OleDeckEditor
				v-else-if="state.content?.kind === 'deck'"
				:key="state.content.revision"
				:slides="state.content.slides"
				@edit="controller.editSlideText"
			/>
			<p v-else-if="!descriptor.contentTab" class="text-xs text-muted-foreground">
				{{ t('pptx.ole.editDialog.unsupported') }}
			</p>
		</div>

		<template #footer>
			<input ref="fileInput" type="file" class="hidden" @change="onFileChange" />
			<DialogFooter
				:actions="[
					{ id: 'replace', label: t('pptx.ole.editDialog.replaceFile'), align: 'start' },
					{ id: 'save', label: t('pptx.ole.editDialog.save'), variant: 'primary' },
				]"
				@action="(id) => (id === 'replace' ? fileInput?.click() : close())"
			/>
		</template>
	</ModalDialog>
</template>
