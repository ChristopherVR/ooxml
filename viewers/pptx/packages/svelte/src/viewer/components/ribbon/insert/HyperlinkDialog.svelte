<script lang="ts">
	import {
		activateModalFocus,
		buildHyperlinkPatch,
		hasExistingLink,
		openDialogDraft,
		seedHyperlinkDraft,
		submitDialogDraft,
	} from 'ooxml-ui/pptx';
	import { untrack } from 'svelte';

	import { useTranslator } from '../../../../i18n/context';
	import type { EditorState } from '../../../editor/editor-state.svelte';
	import { useViewerCustomization } from '../../../state/viewer-customization.svelte';
	import DialogFooter from '../../DialogFooter.svelte';

	const { editor, onclose }: { editor: EditorState; onclose: () => void } = $props();
	const t = useTranslator();
	const initialElement = untrack(() => editor.selectedElement ?? null);
	const element = $derived(editor.selectedElement ?? null);
	const customization = useViewerCustomization();
	const draft = openDialogDraft(
		untrack(() => customization.resolved),
		'hyperlink',
		{
			kind: 'url',
			...seedHyperlinkDraft(initialElement),
		},
	);
	/** Why a host's `dialogHooks.hyperlink` refused the link. */
	let refusal = $state('');
	// eslint-disable-next-line prefer-const
	let url = $state(draft.url);
	// eslint-disable-next-line prefer-const
	let tooltip = $state(draft.tooltip);
	const showRemoveLink = $derived(hasExistingLink(element));

	// Focus goes in, stays in, Escape cancels, and focus returns to where it was opened.
	function modalFocus(node: HTMLElement): { destroy(): void } {
		return { destroy: activateModalFocus(node, { onEscape: () => onclose() }) };
	}

	function submit(link: { url: string; tooltip: string }): void {
		const submission = submitDialogDraft(
			customization.resolved,
			'hyperlink',
			{ kind: 'url', ...link },
			t,
		);
		if (submission.status === 'invalid') {
			refusal = submission.message;
			return;
		}
		if (element && submission.status === 'apply') {
			// buildHyperlinkPatch runs the URL-safety gate (blocks javascript:,
			// data:, vbscript:, mhtml:) and clears actionClick instead of ever
			// persisting an unsafe href.
			editor.applyElementPatch(element.id, buildHyperlinkPatch(element, submission.draft));
		}
		onclose();
	}

	const save = (): void => submit({ url, tooltip });
	const removeLink = (): void => submit({ url: '', tooltip: '' });
</script>

<div class="backdrop">
	<!-- svelte-ignore a11y_no_noninteractive_element_to_interactive_role -->
	<!-- The keys here are the ones the shared dictionary actually defines:
	     `pptx.hyperlink.title` / `.address` / `.screenTip` do not exist, so the
	     translator's key-to-label fallback silently titled this dialog "Title"
	     and labelled its fields "Address" / "Screen Tip" by accident. -->
	<section
		role="dialog"
		tabindex="-1"
		aria-modal="true"
		aria-label={t('pptx.hyperlink.editTitle')}
		use:modalFocus
	>
		<h2>{t('pptx.hyperlink.editTitle')}</h2>
		<label>{t('pptx.hyperlink.urlLabel')}<input type="url" bind:value={url} /></label>
		<label>{t('pptx.hyperlink.tooltipLabel')}<input bind:value={tooltip} /></label>
		{#if refusal}<p role="alert">{refusal}</p>{/if}
		<footer>
			<DialogFooter
				actions={[
					...(showRemoveLink
						? [
								{
									id: 'remove',
									label: t('pptx.hyperlinkDialog.removeLink'),
									variant: 'danger' as const,
									align: 'start' as const,
								},
							]
						: []),
					{ id: 'cancel', label: t('pptx.common.cancel') },
					{ id: 'ok', label: t('pptx.common.ok'), variant: 'primary' },
				]}
				onaction={(id) => (id === 'remove' ? removeLink() : id === 'ok' ? save() : onclose())}
			/>
		</footer>
	</section>
</div>

<style>
	.backdrop {
		position: fixed;
		inset: 0;
		z-index: 1200;
		display: grid;
		place-items: center;
		background: #0009;
	}
	section {
		display: grid;
		width: min(430px, calc(100vw - 32px));
		gap: 13px;
		padding: 20px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 11px;
		background: var(--pptx-card, var(--office-surface, #f3f4f6));
	}
	h2 {
		margin: 0;
		font-size: 15px;
	}
	label {
		display: grid;
		gap: 5px;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		font-size: 11px;
	}
	input {
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 6px;
		padding: 8px;
		background: var(--pptx-muted, var(--office-surface, #f3f4f6));
		color: inherit;
	}
	p {
		margin: 0;
		color: var(--pptx-destructive, #dc2626);
		font-size: 12px;
	}
	footer {
		display: flex;
		justify-content: flex-end;
		gap: 7px;
	}
</style>
