<script lang="ts">
	import {
		cropResetPatch,
		cropResetState,
		imageResetPatch,
		imageResetState,
		DUOTONE_PRESETS,
		PICTURE_ADJUSTMENT_SECTIONS,
		PICTURE_ARTISTIC_SECTIONS,
		PICTURE_EFFECT_SECTIONS,
		pictureDuotonePresetPatch,
		PICTURE_CROP_SECTIONS,
		PICTURE_LAYOUT_SECTIONS,
		replacementPicturePatch,
	} from 'ooxml-ui/pptx';
	/**
	 * ImageSection: the picture card of an `isImageLikeElement` element. Its
	 * adjustments and crop insets are the shared descriptors
	 * (`PICTURE_ADJUSTMENT_SECTIONS`, `PICTURE_CROP_SECTIONS`, `PICTURE_LAYOUT_SECTIONS`) drawn by the
	 * generic `InspectorFields`; the compound picture controls stay native
	 * markup here, and `AltTextSection` draws the alt text after it.
	 */
	import type { PptxElement } from 'pptx-viewer-core';
	import { isImageLikeElement } from 'pptx-viewer-core';

	import { useTranslator } from '../../../i18n/context';
	import type { EditorState } from '../../editor/editor-state.svelte';
	import InspectorFields from './InspectorFields.svelte';

	const { editor, el }: { editor: EditorState; el: PptxElement } = $props();
	const t = useTranslator();

	// G7: `a:picLocks/@noCrop` forbids cropping this specific picture.
	const croppable = $derived(cropResetState(el, editor.editable, true).enabled);
	const resetPictureEnabled = $derived(imageResetState(el, editor.editable, true).enabled);

	function replaceImage(file: File | undefined): void {
		if (!file) {
			return;
		}
		const picture = el;
		if (!isImageLikeElement(picture)) {
			return;
		}
		const reader = new FileReader();
		reader.onload = async () => {
			const patch = await replacementPicturePatch(picture, String(reader.result));
			// The selection may have moved while the picture was read.
			if (el.id === picture.id) {
				editor.patchSelectedFormat(patch as Partial<PptxElement>);
			}
		};
		reader.readAsDataURL(file);
	}
	function resetImage(): void {
		if (resetPictureEnabled) {
			editor.patchSelectedFormat(imageResetPatch());
		}
	}
	function resetCrop(): void {
		if (croppable) {
			editor.patchSelectedFormat(cropResetPatch());
		}
	}
</script>

<div class="pptx-svelte-image-actions">
	<label>
		{t('pptx.image.replaceImage')}<input
			type="file"
			accept="image/*"
			onchange={(event) => replaceImage(event.currentTarget.files?.[0])}
		/>
	</label><button type="button" disabled={!resetPictureEnabled} onclick={resetImage}>
		{t('pptx.image.resetImage')}
	</button>
</div>

<InspectorFields
	sections={PICTURE_ADJUSTMENT_SECTIONS}
	read={(other) => other as typeof el}
	target={el}
	disabled={!editor.editable}
	onpatch={(patch) => editor.patchSelectedFormat(patch)}
/>
<InspectorFields
	sections={PICTURE_CROP_SECTIONS}
	read={(other) => other as typeof el}
	target={el}
	disabled={!croppable}
	onpatch={(patch) => {
		if (croppable) {
			editor.patchSelectedFormat(patch);
		}
	}}
/>

<button type="button" class="pptx-svelte-reset-crop" disabled={!croppable} onclick={resetCrop}>
	{t('pptx.image.resetCrop')}
</button>

<InspectorFields
	sections={PICTURE_LAYOUT_SECTIONS}
	read={(other) => other as typeof el}
	target={el}
	disabled={!editor.editable}
	onpatch={(patch) => editor.patchSelectedFormat(patch)}
/>
<InspectorFields
	sections={PICTURE_ARTISTIC_SECTIONS}
	read={(other) => other as typeof el}
	target={el}
	disabled={!editor.editable}
	onpatch={(patch) => editor.patchSelectedFormat(patch)}
/>
<InspectorFields
	sections={PICTURE_EFFECT_SECTIONS}
	read={(other) => other as typeof el}
	target={el}
	disabled={!editor.editable}
	onpatch={(patch) => editor.patchSelectedFormat(patch)}
	oncolorcommit={(hex) => editor.recordRecentColor(hex)}
/>
<div class="pptx-svelte-duotone">
	<span>{t('pptx.image.duotonePresets')}</span>{#each DUOTONE_PRESETS as preset}
		<button
			type="button"
			data-testid="picture-duotone-preset"
			title={t(preset.labelKey)}
			aria-label={t(preset.labelKey)}
			disabled={!editor.editable}
			style={`--shadow:${preset.shadow};--highlight:${preset.highlight}`}
			onclick={() => editor.patchSelectedFormat(pictureDuotonePresetPatch(el, preset))}
		></button>
	{/each}
</div>

<style>
	.pptx-svelte-duotone {
		display: flex;
		align-items: center;
		flex-wrap: wrap;
		gap: 4px;
		margin-top: 10px;
	}
	.pptx-svelte-duotone > span {
		width: 100%;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		font-size: 10px;
	}
	.pptx-svelte-duotone button {
		width: 24px;
		height: 24px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 50%;
		background: linear-gradient(135deg, var(--shadow) 50%, var(--highlight) 50%);
		color: inherit;
	}
	.pptx-svelte-image-actions {
		display: grid;
		grid-template-columns: 1fr 1fr;
		gap: 6px;
	}
	.pptx-svelte-image-actions label,
	.pptx-svelte-image-actions button {
		display: grid;
		place-items: center;
		min-height: 28px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 5px;
		background: var(--pptx-muted, var(--office-surface, #f3f4f6));
		color: inherit;
		font-size: 10px;
	}
	.pptx-svelte-image-actions input {
		position: absolute;
		width: 1px;
		height: 1px;
		opacity: 0;
	}
	.pptx-svelte-reset-crop {
		width: 100%;
		min-height: 28px;
		margin-top: 8px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 5px;
		background: var(--pptx-muted, var(--office-surface, #f3f4f6));
		color: inherit;
		font-size: 10px;
	}
</style>
