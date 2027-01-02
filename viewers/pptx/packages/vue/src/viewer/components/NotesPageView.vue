<script setup lang="ts">
/**
 * View > Notes Page: a thin adapter around the shared `pptx-ui-notes-page`, which owns the page,
 * its pictures and the notes editor.
 */
import type {
	NotesPageChangeEvent,
	NotesPageObjectsEvent,
	NotesPageSelectEvent,
	NotesPageViewState,
} from 'ooxml-ui/pptx';
import { isDialogAvailable } from 'ooxml-ui/pptx';
import type { PptxElement, TextSegment } from 'pptx-viewer-core';
import { computed } from 'vue';
import { useI18n } from 'vue-i18n';

import { useLinkedContentAllowed } from '../composables/linked-content';
import { useResolvedCustomization } from '../composables/useViewerCustomization';

const props = defineProps<{
	deck: Omit<NotesPageViewState, 'translate' | 'linkedContent' | 'hasEquationDialog'>;
}>();
const emit = defineEmits<{
	notes: [notes: string, segments: TextSegment[], slideIndex: number];
	objects: [slideIndex: number, notesShapes: PptxElement[]];
	select: [index: number];
	close: [];
}>();
const { t } = useI18n();
const linkedContent = useLinkedContentAllowed();
const customization = useResolvedCustomization();
const state = computed<NotesPageViewState>(() => ({
	...props.deck,
	linkedContent: linkedContent.value,
	hasEquationDialog: isDialogAvailable(customization.value, 'equation'),
	translate: (key: string) => t(key),
}));
</script>

<template>
	<pptx-ui-notes-page
		:state.prop="state"
		@notes-page-change="
			(event: NotesPageChangeEvent) =>
				emit('notes', event.detail.notes, event.detail.segments, event.detail.slideIndex)
		"
		@notes-page-objects="
			(event: NotesPageObjectsEvent) =>
				emit('objects', event.detail.slideIndex, event.detail.notesShapes)
		"
		@notes-page-select="(event: NotesPageSelectEvent) => emit('select', event.detail.slideIndex)"
		@notes-page-close="emit('close')"
	/>
</template>
