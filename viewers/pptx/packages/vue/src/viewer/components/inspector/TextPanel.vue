<script setup lang="ts">
import type { ThemeColorPickerCommit } from 'ooxml-ui/pptx';
import {
	CHARACTER_SPACING_SECTIONS,
	PARAGRAPH_SPACING_SECTIONS,
	TEXT_BOX_SECTIONS,
	formatEditPatch,
	text3dInheritsFromTemplate,
	textColorAtHeldSelection,
	textFontSizePtToPx,
	textFontSizePxToPt,
	paragraphStyleAtLiveSelection,
	textStyleTarget,
} from 'ooxml-ui/pptx';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';
import { hasTextProperties } from 'pptx-viewer-core';
import { computed } from 'vue';
import { useI18n } from 'vue-i18n';

import { injectRecentColors } from '../../composables/recent-colors-context';
import { useLiveCharacterStyle } from '../../composables/useLiveCharacterStyle';
import { useLiveElementColor } from '../../composables/useLiveElementColor';
import { useLiveParagraphStyle } from '../../composables/useLiveParagraphStyle';
import { useMixedControls } from '../../composables/useMixedControls';
import RecentColorsRow from '../RecentColorsRow.vue';
import InspectorFields from './InspectorFields.vue';
import Text3DProperties from './Text3DProperties.vue';
import TextEffectsPanel from './TextEffectsPanel.vue';
import TextWarpGallery from './TextWarpGallery.vue';
import ThemeColorSwatchGrid from './ThemeColorSwatchGrid.vue';

/**
 * TextPanel: typography inspector for the Vue `pptx-vue-viewer` editor.
 *
 * Character formatting with the shared character spacing
 * (`CHARACTER_SPACING_SECTIONS`, `part="font"`), and alignment plus the shared
 * Text Box options and paragraph spacing (`TEXT_BOX_SECTIONS`,
 * `PARAGRAPH_SPACING_SECTIONS`, `part="paragraph"`) read from `element.textStyle`.
 * Each control emits a SHALLOW `update` patch carrying the FULL merged
 * `textStyle` so the parent forwards it to `ops.updateElement(id, patch)`.
 *
 * Only text-bearing elements (`hasTextProperties`) expose editable controls;
 * other element types show a muted note instead. After the formatting come the
 * Text Warp gallery, the Text Effects (shadow, glow, reflection) and 3-D text,
 * in that order, as in React's `TextAdvancedSections`.
 */
type AlignValue = NonNullable<TextStyle['align']>;

const props = withDefaults(
	defineProps<{
		element: PptxElement;
		/** Read-only decks keep the Text Warp, Text Effects and 3-D controls visible but inert. */
		canEdit?: boolean;
		/** Format pane section: `font` (characters, effects) or `paragraph` (alignment, text box). */
		part?: 'font' | 'paragraph';
	}>(),
	{ canEdit: true },
);

const emit = defineEmits<{
	update: [patch: Partial<PptxElement>];
}>();

const { t } = useI18n();
const characterStyle = useLiveCharacterStyle(() => props.element);
const paragraphStyle = useLiveParagraphStyle(() => props.element);
const recentColors = injectRecentColors();
const mixed = useMixedControls();

const FONT_OPTIONS: ReadonlyArray<string> = [
	'Arial',
	'Calibri',
	'Cambria',
	'Georgia',
	'Times New Roman',
	'Trebuchet MS',
	'Verdana',
];

const ALIGN_OPTIONS: ReadonlyArray<{ value: AlignValue; labelKey: string }> = [
	{ value: 'left', labelKey: 'pptx.textPanel.alignLeft' },
	{ value: 'center', labelKey: 'pptx.textPanel.alignCenter' },
	{ value: 'right', labelKey: 'pptx.textPanel.alignRight' },
	{ value: 'justify', labelKey: 'pptx.textPanel.alignJustify' },
];

const TOGGLES: ReadonlyArray<{
	key: 'bold' | 'italic' | 'underline' | 'strikethrough';
	label: string;
	titleKey: string;
}> = [
	{ key: 'bold', label: 'B', titleKey: 'pptx.textPanel.bold' },
	{ key: 'italic', label: 'I', titleKey: 'pptx.textPanel.italic' },
	{ key: 'underline', label: 'U', titleKey: 'pptx.textPanel.underline' },
	{ key: 'strikethrough', label: 'S', titleKey: 'pptx.textPanel.strikethrough' },
];

const applicable = computed(() => hasTextProperties(props.element));

const textStyle = computed<TextStyle | undefined>(() =>
	hasTextProperties(props.element) ? props.element.textStyle : undefined,
);

const fontFamily = computed<string>(() => characterStyle.value?.fontFamily ?? '');
const fontSize = computed<number>(() =>
	characterStyle.value?.fontSize !== undefined
		? textFontSizePxToPt(characterStyle.value.fontSize)
		: 18,
);
const color = computed<string>(() => characterStyle.value?.color ?? '#000000');
const colorRef = computed(() => characterStyle.value?.colorRef);
const align = computed<AlignValue | undefined>(() => textStyle.value?.align);

/** Run properties reach every run, body properties the body (shared `formatEditPatch`). */
function patchTextStyle(next: Partial<TextStyle>): void {
	emit('update', formatEditPatch(props.element, { textStyle: next }));
}

function onFontFamily(event: Event): void {
	const value = (event.target as HTMLSelectElement).value;
	patchTextStyle({ fontFamily: value || undefined });
}

function onFontSize(event: Event): void {
	const { value } = event.target as HTMLInputElement;
	if (value === '' && mixed.is('textSize')) {
		return;
	}
	const raw = Number.parseFloat(value);
	const points = Number.isFinite(raw) ? Math.max(1, raw) : 1;
	patchTextStyle({ fontSize: textFontSizePtToPx(points) });
}

/** The native picker: live while dragging, one `update` and one recent colour per pick. */
const colorEvents = useLiveElementColor({
	element: () => props.element,
	colorOf: textColorAtHeldSelection,
	patch: (el, hex) => formatEditPatch(el, { textStyle: { color: hex, colorRef: undefined } }),
	commit: (patch) => emit('update', patch),
});

function onColorPick(hex: string): void {
	patchTextStyle({ color: hex, colorRef: undefined });
	recentColors?.push(hex);
}

function onColorThemePick(commit: ThemeColorPickerCommit): void {
	patchTextStyle({ color: commit.hex, colorRef: commit.ref });
	recentColors?.push(commit.hex);
}

function toggle(key: 'bold' | 'italic' | 'underline' | 'strikethrough'): void {
	// One the selection disagrees on is half pressed: a click switches it on for all of it.
	patchTextStyle({ [key]: mixed.is(key) || !characterStyle.value?.[key] });
}

function isActive(key: 'bold' | 'italic' | 'underline' | 'strikethrough'): boolean {
	return !mixed.is(key) && Boolean(characterStyle.value?.[key]);
}

function setAlign(value: AlignValue): void {
	patchTextStyle({ align: value });
}

function onWarpSelect(style: Pick<TextStyle, 'textWarpPreset'>): void {
	patchTextStyle(style);
}
</script>

<template>
	<div class="pptx-vue-text-panel flex flex-col gap-2 p-2">
		<h3
			v-if="!props.part"
			class="pptx-vue-text-title text-xs font-semibold uppercase tracking-wide text-muted-foreground"
		>
			{{ t('pptx.textPanel.title') }}
		</h3>

		<p v-if="!applicable" class="pptx-vue-text-muted text-xs text-muted-foreground">
			{{ t('pptx.textPanel.noTextProperties') }}
		</p>

		<div v-else class="pptx-vue-text-fields flex flex-col gap-2">
			<template v-if="props.part !== 'paragraph'">
				<label class="pptx-vue-text-field flex flex-col gap-1">
					<span class="pptx-vue-text-label text-muted-foreground">{{
						t('pptx.textPanel.font')
					}}</span>
					<pptx-ui-select
						:aria-label="t('pptx.textPanel.font')"
						class="pptx-vue-text-input w-full bg-muted border border-border rounded px-2 py-1 max-md:min-h-[44px]"
						v-bind="mixed.look('textFont', 'select')"
						:value="fontFamily"
						@change="onFontFamily"
					>
						<option value="">{{ t('pptx.textPanel.default') }}</option>
						<option v-for="font in FONT_OPTIONS" :key="font" :value="font">
							{{ font }}
						</option>
						<option v-if="fontFamily && !FONT_OPTIONS.includes(fontFamily)" :value="fontFamily">
							{{ fontFamily }}
						</option>
					</pptx-ui-select>
				</label>

				<div class="pptx-vue-text-row grid grid-cols-2 gap-2">
					<label class="pptx-vue-text-field flex flex-col gap-1">
						<span class="pptx-vue-text-label text-muted-foreground">{{
							t('pptx.textPanel.size')
						}}</span>
						<input
							type="number"
							class="pptx-vue-text-input w-full bg-muted border border-border rounded px-2 py-1 max-md:min-h-[44px]"
							min="1"
							step="any"
							v-bind="mixed.look('textSize', 'number')"
							:value="mixed.is('textSize') ? '' : fontSize"
							@input="onFontSize"
						/>
					</label>
					<label class="pptx-vue-text-field flex flex-col gap-1">
						<span class="pptx-vue-text-label text-muted-foreground">{{
							t('pptx.textPanel.color')
						}}</span>
						<input
							type="color"
							class="pptx-vue-text-color w-full h-8 bg-muted border border-border rounded p-0.5"
							v-bind="mixed.look('textColor')"
							:value="color"
							v-on="colorEvents"
						/>
					</label>
				</div>
				<ThemeColorSwatchGrid
					:selected-ref="mixed.is('textColor') ? undefined : colorRef"
					:selected-hex="mixed.is('textColor') ? undefined : color"
					@pick="onColorThemePick"
				/>
				<RecentColorsRow
					v-if="recentColors"
					:colors="recentColors.recent.value"
					@pick="onColorPick"
				/>

				<div class="pptx-vue-text-field flex flex-col gap-1">
					<span class="pptx-vue-text-label text-muted-foreground">{{
						t('pptx.textPanel.style')
					}}</span>
					<div class="pptx-vue-text-toggles flex flex-wrap gap-1">
						<button
							v-for="tg in TOGGLES"
							:key="tg.key"
							type="button"
							class="pptx-vue-text-toggle min-w-8 rounded border border-border px-2 py-1 transition-colors max-md:min-h-[44px] max-md:min-w-[44px]"
							:class="[
								isActive(tg.key)
									? 'pptx-vue-text-toggle-active bg-primary text-white font-semibold'
									: 'bg-muted hover:bg-accent',
								mixed.is(tg.key) && 'outline-dashed outline-1 -outline-offset-2',
							]"
							:aria-label="t(tg.titleKey)"
							:aria-pressed="mixed.is(tg.key) ? 'mixed' : isActive(tg.key)"
							v-bind="{ title: t(tg.titleKey), ...mixed.look(tg.key, 'select') }"
							@click="toggle(tg.key)"
						>
							{{ tg.label }}
						</button>
					</div>
				</div>

				<InspectorFields
					:sections="CHARACTER_SPACING_SECTIONS"
					:read="textStyleTarget"
					:target="characterStyle"
					:disabled="!props.canEdit"
					@patch="patchTextStyle"
				/>
			</template>

			<template v-if="props.part !== 'font'">
				<div class="pptx-vue-text-field flex flex-col gap-1">
					<span class="pptx-vue-text-label text-muted-foreground">
						{{ t('pptx.textPanel.horizontalAlign') }}
					</span>
					<div class="pptx-vue-text-toggles flex flex-wrap gap-1">
						<button
							v-for="opt in ALIGN_OPTIONS"
							:key="opt.value"
							type="button"
							class="pptx-vue-text-toggle min-w-8 rounded border border-border px-2 py-1 transition-colors max-md:min-h-[44px] max-md:min-w-[44px]"
							:class="
								align === opt.value
									? 'pptx-vue-text-toggle-active bg-primary text-white font-semibold'
									: 'bg-muted hover:bg-accent'
							"
							:aria-pressed="align === opt.value"
							:title="t(opt.labelKey)"
							@click="setAlign(opt.value)"
						>
							{{ t(opt.labelKey) }}
						</button>
					</div>
				</div>

				<InspectorFields
					:sections="TEXT_BOX_SECTIONS"
					:read="textStyleTarget"
					:target="textStyle"
					:disabled="!props.canEdit"
					@patch="patchTextStyle"
				/>

				<InspectorFields
					:sections="PARAGRAPH_SPACING_SECTIONS"
					:target="paragraphStyle"
					:read="paragraphStyleAtLiveSelection"
					:disabled="!props.canEdit"
					@patch="patchTextStyle"
				/>
			</template>

			<template v-if="props.part !== 'paragraph'">
				<TextWarpGallery :ts="textStyle" :disabled="!props.canEdit" @select="onWarpSelect" />

				<TextEffectsPanel
					:ts="characterStyle"
					:disabled="!props.canEdit"
					@update="patchTextStyle"
				/>

				<Text3DProperties
					:ts="characterStyle"
					:inherits="text3dInheritsFromTemplate(props.element)"
					:disabled="!props.canEdit"
					@update="patchTextStyle"
				/>
			</template>
		</div>
	</div>
</template>
