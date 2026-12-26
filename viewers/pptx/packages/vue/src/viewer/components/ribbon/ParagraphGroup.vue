<script setup lang="ts">
import {
	deferWhileComposing,
	elementBulletKind,
	getInlineEditorSelectionResult,
	homeGalleryApply,
	homeGalleryControls,
	homeSnapshotTranslator,
	paragraphHomeAction,
	paragraphHomeControls,
	paragraphHomeFormat,
	selectionBulletKind,
	steppedParagraphIndent,
	withHomeGalleries,
} from 'ooxml-ui/pptx';
import type { RibbonHomeRequestEvent } from 'ooxml-ui/pptx';
/**
 * ParagraphGroup: the Home tab's Paragraph group. The list toggles with their
 * Bullets / Numbering library galleries, indent, alignment, line spacing, text
 * direction and columns are all the shared `pptx-ui-ribbon-home-paragraph`
 * element; this adapter reflects the text style and gallery descriptors into it
 * and maps each intent onto the existing undoable text-style edit.
 */
import { hasTextProperties } from 'pptx-viewer-core';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';
import { computed } from 'vue';
import { useI18n } from 'vue-i18n';

import { useLiveParagraphStyle } from '../../composables/useLiveParagraphStyle';
import { useMixedHome } from '../../composables/useMixedHome';
import { useRibbonGalleryHost } from '../../composables/useRibbonGalleryHost';
import { getEffectiveTextStyle } from './effective-text-style';
import type { TableCellEditorState } from './ribbon-types';

interface Props {
	canEdit: boolean;
	selectedElement: PptxElement | null;
	tableEditorState?: TableCellEditorState | null;
	onUpdateTextStyle: (updates: Partial<TextStyle>) => void;
}

const props = defineProps<Props>();
const { t, locale } = useI18n();
const gallery = useRibbonGalleryHost();
const showMixed = useMixedHome();

const hasSel = computed(() => Boolean(props.selectedElement));
const canMut = computed(() => hasSel.value && props.canEdit);
const isTextEl = computed(
	() => hasSel.value && props.selectedElement !== null && hasTextProperties(props.selectedElement),
);
const canFormat = computed(
	() => isTextEl.value || (hasSel.value && props.selectedElement?.type === 'table'),
);
const enabled = computed(() => canMut.value && canFormat.value);
const effectiveTs = computed(() =>
	getEffectiveTextStyle(props.selectedElement, props.tableEditorState),
);
/** The paragraphs being edited; a table has none of its own and shows its cells' style. */
const paragraphStyle = useLiveParagraphStyle(() => props.selectedElement);
/** Table cells keep their list kind in the cell style; text elements read their paragraphs. */
const listKind = computed(() => {
	if (!props.selectedElement) {
		return 'none';
	}
	if (isTextEl.value) {
		return elementBulletKind(props.selectedElement);
	}
	const kind = effectiveTs.value?.listType;
	return kind === 'bullet' || kind === 'numbered' ? kind : 'none';
});

function currentListKind() {
	const element = props.selectedElement;
	if (!element || !hasTextProperties(element)) {
		return 'none';
	}
	const result = getInlineEditorSelectionResult(element.textSegments, { preserveCaret: true });
	return result.kind === 'supported' &&
		(!result.snapshot || result.snapshot.elementId === element.id)
		? selectionBulletKind(element, result.selection, result.snapshot?.textSegments)
		: undefined;
}

/** `mixed`: some selected elements have this list already, and the others get it too. */
function toggleList(kind: 'bullet' | 'numbered', mixed = false): void {
	if (!canMut.value || !canFormat.value) {
		return;
	}
	if (!isTextEl.value) {
		props.onUpdateTextStyle({ listType: effectiveTs.value?.listType === kind ? 'none' : kind });
		return;
	}
	// The list kind is unknown until an IME has finished its characters.
	if (
		deferWhileComposing(
			() => props.selectedElement?.id,
			() => toggleList(kind, mixed),
		)
	) {
		return;
	}
	const current = currentListKind();
	if (current === undefined) {
		return;
	}
	props.onUpdateTextStyle({ listType: current === kind && !mixed ? 'none' : kind });
}

const paragraphState = computed(() => ({
	controls: withHomeGalleries(
		showMixed(
			paragraphHomeControls({
				enabled: enabled.value,
				list: listKind.value === 'mixed' ? 'none' : listKind.value,
				...paragraphHomeFormat(paragraphStyle.value ?? effectiveTs.value),
			}),
		),
		homeGalleryControls('paragraph', gallery.context.value, enabled.value),
		enabled.value,
	),
	// The locale is read so a language switch re-translates the shared labels.
	locale: locale.value,
	translate: homeSnapshotTranslator(['paragraph'], t),
}));

function request(event: RibbonHomeRequestEvent): void {
	const { id, value } = event.detail;
	if (!canFormat.value || !props.selectedElement) {
		return;
	}
	switch (id) {
		case 'home.paragraph.bullets':
		case 'home.paragraph.numbering':
			if (value === undefined) {
				toggleList(id === 'home.paragraph.bullets' ? 'bullet' : 'numbered', event.detail.mixed);
			} else {
				const result = homeGalleryApply('paragraph', id, String(value), gallery.context.value);
				if (result && gallery.editable?.value !== false) {
					gallery.dispatch(result);
				}
			}
			return;
		case 'home.paragraph.alignText':
		case 'home.paragraph.convertToSmartArt': {
			const result =
				value === undefined
					? null
					: homeGalleryApply('paragraph', id, String(value), gallery.context.value);
			if (result && gallery.editable?.value !== false) {
				gallery.dispatch(result);
			}
			return;
		}
		case 'home.paragraph.lineSpacing':
			props.onUpdateTextStyle({ lineSpacing: Number(value) });
			return;
		case 'home.paragraph.textDirection':
			props.onUpdateTextStyle({ textDirection: value as TextStyle['textDirection'] });
			return;
		case 'home.paragraph.columns':
			props.onUpdateTextStyle({ columnCount: Number(value) });
			return;
	}
	const action = paragraphHomeAction(id);
	if (action?.kind === 'indent') {
		props.onUpdateTextStyle(
			steppedParagraphIndent(props.selectedElement, action.delta, effectiveTs.value),
		);
	} else if (action) {
		props.onUpdateTextStyle({ align: action.align });
	}
}
</script>

<template>
	<div class="flex flex-col items-center gap-0.5" data-ribbon-group="home.paragraph">
		<div class="flex items-center gap-1" data-pptx-chrome="paragraph-controls">
			<pptx-ui-ribbon-home-paragraph :state.prop="paragraphState" @home-request="request" />
		</div>
		<span data-pptx-chrome="ribbon-group-label">{{ t('pptx.ribbon.paragraph') }}</span>
	</div>
</template>
