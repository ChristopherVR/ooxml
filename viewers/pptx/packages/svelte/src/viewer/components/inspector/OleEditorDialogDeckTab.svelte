<script lang="ts">
	/**
	 * The "deck" content tab of `OleEditorDialog`, mirroring React's `OleDeckEditor`: every
	 * text-bearing shape of every slide, not just a "title" slot.
	 * It reports every blur: the shared controller, which `OleEditorDialog` owns, reads and writes
	 * the content and sees whether anything changed.
	 */
	import type { OleNestedDeckSlideDetail } from 'pptx-viewer-core';

	import { useTranslator } from '../../../i18n/context';

	const {
		slides,
		onedit,
	}: {
		slides: OleNestedDeckSlideDetail[] | undefined;
		onedit: (slideIndex: number, elementId: string, text: string) => void;
	} = $props();
	const t = useTranslator();
</script>

{#if !slides || slides.length === 0}
	<p class="hint">{t('pptx.ole.editDialog.deckEmpty')}</p>
{:else}
	<div class="slides">
		{#each slides as slide (slide.index)}
			<div class="slide-group">
				<span class="label">
					{t('pptx.ole.editDialog.deckSlideLabel', { number: slide.index + 1 })}
				</span>
				{#if slide.elements.length === 0}
					<p class="hint">{t('pptx.ole.editDialog.deckEmpty')}</p>
				{:else}
					{#each slide.elements as element (element.elementId)}
						<input
							type="text"
							value={element.text}
							onblur={(event) => onedit(slide.index, element.elementId, event.currentTarget.value)}
						/>
					{/each}
				{/if}
			</div>
		{/each}
	</div>
{/if}

<style>
	.hint {
		margin: 0;
		font-size: 11px;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
	}

	.slides {
		display: flex;
		flex-direction: column;
		gap: 12px;
	}

	.slide-group {
		display: flex;
		flex-direction: column;
		gap: 6px;
	}

	.label {
		font-size: 11px;
		font-weight: 600;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
	}

	input {
		box-sizing: border-box;
		width: 100%;
		padding: 6px 8px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: var(--pptx-radius, var(--office-radius, 4px));
		background: var(--pptx-muted, var(--office-surface, #f3f4f6));
		color: inherit;
		font: inherit;
	}

	input:focus {
		outline: 2px solid var(--pptx-primary, var(--office-accent, #2563eb));
		outline-offset: -1px;
	}
</style>
