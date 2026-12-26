<script setup lang="ts">
import type { ChangeCaseMode } from 'ooxml-ui/pptx';
import { describeFontSizeStep, elementAtLiveSelection, textFontSizePtToPx } from 'ooxml-ui/pptx';
/** Vue's Home character-formatting controls and thin editor wiring. */
import { hasTextProperties } from 'pptx-viewer-core';
import type { PptxElement, PptxThemeColorRef, TextStyle } from 'pptx-viewer-core';
import { computed } from 'vue';
import { useI18n } from 'vue-i18n';

import { getEffectiveTextStyle } from './effective-text-style';
import FontHomeControls from './FontHomeControls.vue';
import FontPickers from './FontPickers.vue';
import { homeTableOf } from './home-table';
import ParagraphGroup from './ParagraphGroup.vue';
import { SEP } from './ribbon-constants';
import type { TableCellEditorState } from './ribbon-types';

interface Props {
	canEdit: boolean;
	selectedElement: PptxElement | null;
	tableEditorState?: TableCellEditorState | null;
	onUpdateTextStyle: (updates: Partial<TextStyle>) => void;
	onTransformTextCase: (mode: ChangeCaseMode) => void;
	/** Theme major/minor latin faces, leading the font dropdown. */
	themeFonts?: { heading?: string; body?: string };
	/** Families the deck embeds, offered as their own dropdown group. */
	embeddedFontFamilies?: readonly string[];
	/** Families registered this session via File > Options > Fonts. */
	customFontFamilies?: readonly string[];
}

const props = defineProps<Props>();

const { t } = useI18n();

const hasSel = computed(() => Boolean(props.selectedElement));
const canMut = computed(() => hasSel.value && props.canEdit);
const isTextEl = computed(
	() => hasSel.value && props.selectedElement !== null && hasTextProperties(props.selectedElement),
);
const isTable = computed(() => hasSel.value && props.selectedElement?.type === 'table');
// Enable formatting for text elements AND table cells
const canFormat = computed(() => isTextEl.value || isTable.value);
const effectiveTs = computed(() =>
	getEffectiveTextStyle(props.selectedElement, props.tableEditorState),
);

const currentColor = computed(() =>
	isTextEl.value && props.selectedElement && hasTextProperties(props.selectedElement)
		? (props.selectedElement.textSegments?.[0]?.style?.color ??
			props.selectedElement.textStyle?.color ??
			'#000000')
		: (effectiveTs.value?.color ?? '#000000'),
);

const currentColorThemeRef = computed<PptxThemeColorRef | undefined>(() =>
	isTextEl.value && props.selectedElement && hasTextProperties(props.selectedElement)
		? (props.selectedElement.textSegments?.[0]?.style?.colorRef ??
			props.selectedElement.textStyle?.colorRef)
		: undefined,
);

const currentHighlight = computed(() =>
	isTextEl.value && props.selectedElement && hasTextProperties(props.selectedElement)
		? (props.selectedElement.textSegments?.[0]?.style?.highlightColor ??
			props.selectedElement.textStyle?.highlightColor ??
			'#ffff00')
		: (effectiveTs.value?.highlightColor ?? '#ffff00'),
);

function handleColorChange(color: string, ref?: PptxThemeColorRef): void {
	if (!canFormat.value) {
		return;
	}
	props.onUpdateTextStyle({ color, colorRef: ref });
}

function handleHighlightChange(highlightColor: string): void {
	if (!canFormat.value) {
		return;
	}
	props.onUpdateTextStyle({ highlightColor });
}

const table = computed(() => homeTableOf(props.selectedElement, props.tableEditorState));

/** The style a toggle or size step starts from: of the text selected in the open editor, if any. */
function selectedTs(): TextStyle | undefined {
	const source = props.selectedElement && elementAtLiveSelection(props.selectedElement);
	return source && source !== props.selectedElement && hasTextProperties(source)
		? source.textStyle
		: effectiveTs.value;
}

/** `mixed`: some selected elements have the format already, and the others get it too. */
function handleFmtClick(id: string, mixed = false): void {
	if (!canFormat.value || !props.selectedElement) {
		return;
	}
	if (id === 'bold' || id === 'italic' || id === 'underline' || id === 'strikethrough') {
		props.onUpdateTextStyle({ [id]: mixed || !selectedTs()?.[id] });
	}
}

function handleIncreaseFontSize(): void {
	if (!canFormat.value || !props.selectedElement) {
		return;
	}
	const current = selectedTs()?.fontSize ?? (isTextEl.value ? textFontSizePtToPx(18) : 18);
	const delta = isTextEl.value ? textFontSizePtToPx(2) : 2;
	props.onUpdateTextStyle(describeFontSizeStep({ fontSize: current + delta }, (pt) => pt + 2));
}

function handleDecreaseFontSize(): void {
	if (!canFormat.value || !props.selectedElement) {
		return;
	}
	const current = selectedTs()?.fontSize ?? (isTextEl.value ? textFontSizePtToPx(18) : 18);
	const delta = isTextEl.value ? textFontSizePtToPx(2) : 2;
	const minimum = isTextEl.value ? textFontSizePtToPx(1) : 1;
	props.onUpdateTextStyle(
		describeFontSizeStep({ fontSize: Math.max(minimum, current - delta) }, (pt) => pt - 2),
	);
}

function handleClearFormatting(): void {
	if (!canFormat.value) {
		return;
	}
	props.onUpdateTextStyle({
		bold: false,
		italic: false,
		underline: false,
		strikethrough: false,
		highlightColor: undefined,
	});
}

/* ── Text Shadow ── */
function handleToggleTextShadow(mixed = false): void {
	if (!canFormat.value) {
		return;
	}
	const hasShadow = !mixed && Boolean(effectiveTs.value?.textShadowColor);
	if (hasShadow) {
		props.onUpdateTextStyle({ textShadowColor: undefined });
	} else {
		props.onUpdateTextStyle({
			textShadowColor: '#000000',
			textShadowBlur: 2,
			textShadowOffsetX: 1,
			textShadowOffsetY: 1,
		});
	}
}

function handleCharSpacing(value: number): void {
	if (canFormat.value) {
		props.onUpdateTextStyle({ characterSpacing: value });
	}
}
function handleChangeCase(value: ChangeCaseMode): void {
	if (!canFormat.value) {
		return;
	}
	props.onTransformTextCase(value);
}
</script>

<template>
	<!-- ── Font group ── -->
	<div class="flex flex-col items-center gap-0.5" data-ribbon-group="home.font">
		<div class="flex items-center gap-1" data-pptx-chrome="font-controls">
			<FontPickers
				:can-edit="props.canEdit"
				:selected-element="props.selectedElement"
				:table-editor-state="props.tableEditorState"
				:on-update-text-style="props.onUpdateTextStyle"
				:theme-fonts="props.themeFonts"
				:embedded-font-families="props.embeddedFontFamilies"
				:custom-font-families="props.customFontFamilies"
			/>
			<FontHomeControls
				:disabled="!canMut || !canFormat"
				:text-style="effectiveTs"
				:color="currentColor"
				:color-ref="currentColorThemeRef"
				:highlight="currentHighlight"
				:table="table"
				@format="handleFmtClick"
				@shadow="handleToggleTextShadow"
				@increase="handleIncreaseFontSize"
				@decrease="handleDecreaseFontSize"
				@clear="handleClearFormatting"
				@color="handleColorChange"
				@highlight="handleHighlightChange"
				@spacing="handleCharSpacing"
				@case="handleChangeCase"
			/>
		</div>
		<span data-pptx-chrome="ribbon-group-label">{{ t('pptx.ribbon.font') }}</span>
	</div>

	<div :class="SEP" />

	<!-- ── Paragraph group ── -->
	<ParagraphGroup
		:can-edit="props.canEdit"
		:selected-element="props.selectedElement"
		:table-editor-state="props.tableEditorState"
		:on-update-text-style="props.onUpdateTextStyle"
	/>
</template>
