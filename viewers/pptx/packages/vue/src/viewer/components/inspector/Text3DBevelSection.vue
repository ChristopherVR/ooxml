<script setup lang="ts">
import { BEVEL_PRESETS, TEXT_3D_MAX_BEVEL_PT, clampText3dPt, text3dEmuToPt } from 'ooxml-ui/pptx';
import type { BevelPresetType } from 'pptx-viewer-core';
import { useI18n } from 'vue-i18n';

import { useMixedControls } from '../../composables/useMixedControls';

/**
 * Text3DBevelSection: one bevel editor (type / width / height), reused for the
 * top and bottom bevels of `Text3DProperties`. Widths and heights are shown in
 * points and emitted in points (clamped by the shared `text-3d-fields` limits);
 * the parent converts to EMU. Mirrors the React `BevelSection` sub-component.
 */
const props = defineProps<{
	label: string;
	/** The bevel it edits: where the selection disagrees on it, its controls look mixed. */
	edge: 'bevelTop' | 'bevelBottom';
	bevelType: BevelPresetType | undefined;
	bevelWidth: number | undefined;
	bevelHeight: number | undefined;
	disabled?: boolean;
}>();

const emit = defineEmits<{
	typeChange: [value: BevelPresetType];
	widthChange: [value: number];
	heightChange: [value: number];
}>();

const { t } = useI18n();
const mixed = useMixedControls();

const INPUT_CLS = 'bg-muted border border-border rounded px-2 py-1 max-md:min-h-[44px]';

/** The number typed; undefined for none, as in a box emptied because the selection disagrees. */
function sizeOf(event: Event, side: 'Width' | 'Height'): number | undefined {
	const { value } = event.target as HTMLInputElement;
	const size = Number(value);
	return Number.isFinite(size) && (value !== '' || !mixed.is(`${props.edge}${side}`))
		? size
		: undefined;
}

function onType(event: Event): void {
	emit('typeChange', (event.target as HTMLSelectElement).value as BevelPresetType);
}
function onWidth(event: Event): void {
	const v = sizeOf(event, 'Width');
	if (v !== undefined) {
		emit('widthChange', clampText3dPt(v, TEXT_3D_MAX_BEVEL_PT));
	}
}
function onHeight(event: Event): void {
	const v = sizeOf(event, 'Height');
	if (v !== undefined) {
		emit('heightChange', clampText3dPt(v, TEXT_3D_MAX_BEVEL_PT));
	}
}
</script>

<template>
	<div class="pptx-vue-text3d-bevel space-y-1 pl-4">
		<span class="text-[11px] text-muted-foreground">{{ props.label }}</span>
		<div class="grid grid-cols-3 gap-2">
			<label class="flex flex-col gap-1">
				<span class="text-muted-foreground">{{ t('pptx.text3d.bevelType') }}</span>
				<pptx-ui-select
					:aria-label="t('pptx.text3d.bevelType')"
					:class="INPUT_CLS"
					v-bind="mixed.look(`${props.edge}Type`, 'select')"
					:value="props.bevelType ?? 'none'"
					:disabled="props.disabled"
					@change="onType"
				>
					<option v-for="opt in BEVEL_PRESETS" :key="opt.value" :value="opt.value">
						{{ t(opt.labelKey) }}
					</option>
				</pptx-ui-select>
			</label>
			<label class="flex flex-col gap-1">
				<span class="text-muted-foreground">{{ t('pptx.text3d.bevelWidth') }}</span>
				<input
					type="number"
					min="0"
					:max="TEXT_3D_MAX_BEVEL_PT"
					step="1"
					:class="INPUT_CLS"
					:disabled="props.disabled"
					v-bind="mixed.look(`${props.edge}Width`, 'number')"
					:value="mixed.is(`${props.edge}Width`) ? '' : text3dEmuToPt(props.bevelWidth)"
					@input="onWidth"
				/>
			</label>
			<label class="flex flex-col gap-1">
				<span class="text-muted-foreground">{{ t('pptx.text3d.bevelHeight') }}</span>
				<input
					type="number"
					min="0"
					:max="TEXT_3D_MAX_BEVEL_PT"
					step="1"
					:class="INPUT_CLS"
					:disabled="props.disabled"
					v-bind="mixed.look(`${props.edge}Height`, 'number')"
					:value="mixed.is(`${props.edge}Height`) ? '' : text3dEmuToPt(props.bevelHeight)"
					@input="onHeight"
				/>
			</label>
		</div>
	</div>
</template>
