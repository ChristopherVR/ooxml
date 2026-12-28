<script lang="ts">
	import {
		activateModalFocus,
		buildOleEditDialogDescriptor,
		createOleContentController,
	} from 'ooxml-ui/pptx';
	import type { OlePptxElement, PptxElement } from 'pptx-viewer-core';
	import { onDestroy } from 'svelte';

	import { useTranslator } from '../../../i18n/context';
	import type { EditorState } from '../../editor/editor-state.svelte';
	import { controllerState } from '../../state/controller-state';
	/**
	 * OleEditorDialog: "Edit content" modal for an embedded OLE object,
	 * mirroring React's `OleEditorDialog.tsx`. Which content tab it shows
	 * (spreadsheet grid / document paragraphs / nested-deck slide titles, or
	 * just Replace File) comes from the shared, framework-neutral
	 * `buildOleEditDialogDescriptor`; the actual tab is delegated to one of
	 * `OleEditorDialogSheetTab` / `OleEditorDialogDocumentTab` /
	 * `OleEditorDialogDeckTab`, split into their own files (a `.svelte` file
	 * can only default-export one component, unlike React's
	 * `OleEditorDialogTabs.tsx`) to respect the 300-LOC file limit.
	 *
	 * Replace File is always offered regardless of payload kind and lives here
	 * (not in a tab) since it applies to every kind, including an unsupported
	 * one. The shared `createOleContentController` loads the codecs when the
	 * dialog opens and writes each edit back, through the same
	 * `editor.applyElementPatch` path every other inspector field uses, so
	 * undo/history/collaboration sync works exactly like a typed-field edit.
	 */
	import DialogFooter from '../DialogFooter.svelte';
	import OleEditorDialogDeckTab from './OleEditorDialogDeckTab.svelte';
	import OleEditorDialogDocumentTab from './OleEditorDialogDocumentTab.svelte';
	import OleEditorDialogSheetTab from './OleEditorDialogSheetTab.svelte';

	const {
		editor,
		el,
		open,
		onclose,
	}: {
		editor: EditorState;
		el: OlePptxElement;
		open: boolean;
		onclose: () => void;
	} = $props();
	const t = useTranslator();

	let fileInputEl = $state<HTMLInputElement | null>(null);

	const controller = createOleContentController();
	const view = controllerState(controller);
	const shown = $derived(view.current.content);

	$effect(() => {
		const { id } = el;
		if (open) {
			controller.open(el, (patch) => editor.applyElementPatch(id, patch as Partial<PptxElement>));
		} else {
			controller.close();
		}
	});
	onDestroy(() => controller.close());

	const descriptor = $derived(buildOleEditDialogDescriptor(el));

	async function handleReplaceFile(file: File): Promise<void> {
		if (await controller.replaceFile(file)) {
			onclose();
		}
	}

	function onFileChange(event: Event): void {
		const input = event.currentTarget as HTMLInputElement;
		const file = input.files?.[0];
		if (file) {
			void handleReplaceFile(file);
		}
		input.value = '';
	}

	/** Focus goes in and stays in, Escape closes, and focus returns to the opener. */
	function modalFocus(node: HTMLElement): { destroy(): void } {
		return { destroy: activateModalFocus(node, { onEscape: () => onclose() }) };
	}

	function onBackdropClick(event: MouseEvent): void {
		if (event.target === event.currentTarget) {
			onclose();
		}
	}
</script>

{#if open}
	<!-- svelte-ignore a11y_no_noninteractive_element_interactions -->
	<div
		class="backdrop"
		onclick={onBackdropClick}
		onkeydown={(event) => event.stopPropagation()}
		role="presentation"
	>
		<!-- svelte-ignore a11y_no_noninteractive_element_to_interactive_role -->
		<section
			use:modalFocus
			role="dialog"
			tabindex="-1"
			aria-modal="true"
			aria-label={t(descriptor.titleKey)}
		>
			<header>
				<h2>{t(descriptor.titleKey)}</h2>
				<button type="button" class="close" aria-label={t('pptx.settings.close')} onclick={onclose}>
					&times;
				</button>
			</header>

			<div class="content">
				{#if descriptor.contentTab && view.current.loading}
					<p class="unsupported">{t('pptx.ole.editDialog.loading')}</p>
				{/if}
				{#if view.current.errorKey}
					<p class="error" role="alert">{t(view.current.errorKey)}</p>
				{/if}
				{#key shown?.revision}
					{#if shown?.kind === 'sheet'}
						<OleEditorDialogSheetTab grid={shown.grid} onedit={controller.editCell} />
					{:else if shown?.kind === 'document'}
						<OleEditorDialogDocumentTab
							paragraphs={shown.paragraphs}
							onedit={controller.editParagraph}
						/>
					{:else if shown?.kind === 'deck'}
						<OleEditorDialogDeckTab slides={shown.slides} onedit={controller.editSlideText} />
					{:else if !descriptor.contentTab}
						<p class="unsupported">{t('pptx.ole.editDialog.unsupported')}</p>
					{/if}
				{/key}
			</div>

			<footer>
				<input
					bind:this={fileInputEl}
					type="file"
					class="hidden-file-input"
					onchange={onFileChange}
				/>
				<DialogFooter
					actions={[
						{ id: 'replace', label: t('pptx.ole.editDialog.replaceFile'), align: 'start' },
						{ id: 'save', label: t('pptx.ole.editDialog.save'), variant: 'primary' },
					]}
					onaction={(id) => (id === 'replace' ? fileInputEl?.click() : onclose())}
				/>
			</footer>
		</section>
	</div>
{/if}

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
		display: flex;
		flex-direction: column;
		gap: 12px;
		width: min(560px, calc(100vw - 32px));
		max-height: 80vh;
		overflow-y: auto;
		padding: 18px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 11px;
		background: var(--pptx-card, var(--office-surface, #f3f4f6));
		color: var(--pptx-foreground, var(--office-foreground, #1f2937));
	}

	header {
		display: flex;
		align-items: center;
		justify-content: space-between;
	}

	h2 {
		margin: 0;
		font-size: 14px;
	}

	.close {
		border: none;
		background: none;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		font-size: 16px;
		cursor: pointer;
		padding: 2px 6px;
		border-radius: var(--pptx-radius, var(--office-radius, 4px));
	}

	.close:hover {
		background: var(--pptx-accent, var(--office-selected, #e5e7eb));
		color: var(--pptx-accent-foreground, var(--office-foreground, #1f2937));
	}

	.content {
		display: flex;
		flex-direction: column;
		gap: 8px;
		font-size: 12px;
	}

	.error {
		margin: 0;
		font-size: 11px;
		color: var(--pptx-destructive, var(--office-danger, #b91c1c));
	}

	.unsupported {
		margin: 0;
		font-size: 11px;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
	}

	.hidden-file-input {
		display: none;
	}

	footer {
		display: flex;
		align-items: center;
		justify-content: space-between;
		gap: 8px;
	}
</style>
