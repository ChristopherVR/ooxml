<script lang="ts">
	/**
	 * The "document" content tab of `OleEditorDialog`, mirroring React's `OleDocumentEditor`.
	 * It reports every blur: the shared controller, which `OleEditorDialog` owns, reads and writes
	 * the content and sees whether anything changed.
	 */
	import { useTranslator } from '../../../i18n/context';

	const {
		paragraphs,
		onedit,
	}: {
		paragraphs: string[] | undefined;
		onedit: (index: number, text: string) => void;
	} = $props();
	const t = useTranslator();
</script>

{#if !paragraphs || paragraphs.length === 0}
	<p class="hint">{t('pptx.ole.editDialog.emptyDocument')}</p>
{:else}
	<div class="paragraphs">
		{#each paragraphs as paragraph, index (index)}
			<textarea
				rows="2"
				value={paragraph}
				onblur={(event) => onedit(index, event.currentTarget.value)}
			></textarea>
		{/each}
	</div>
{/if}

<style>
	.hint {
		margin: 0;
		font-size: 11px;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
	}

	.paragraphs {
		display: flex;
		flex-direction: column;
		gap: 8px;
	}

	textarea {
		box-sizing: border-box;
		width: 100%;
		padding: 6px 8px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: var(--pptx-radius, var(--office-radius, 4px));
		background: var(--pptx-muted, var(--office-surface, #f3f4f6));
		color: inherit;
		font: inherit;
		resize: vertical;
	}

	textarea:focus {
		outline: 2px solid var(--pptx-primary, var(--office-accent, #2563eb));
		outline-offset: -1px;
	}
</style>
