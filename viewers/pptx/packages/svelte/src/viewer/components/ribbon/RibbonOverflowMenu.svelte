<script lang="ts">
	/**
	 * RibbonOverflowMenu: the "..." (more actions) button React keeps at the far
	 * right of the toolbar's primary row (`OverflowMenu.tsx`). React has NO
	 * standalone Export button up here; the export/print actions live inside this
	 * overflow popup instead. This binding mirrors that: the ellipsis trigger
	 * opens a fixed-position popup (fixed so it escapes any ancestor clipping,
	 * matching React's `RibbonMenu` pattern) listing the export + print actions,
	 * plus every other File/Options action React exposes here (save-as variants,
	 * copy-as-image, document properties, accessibility check, keyboard
	 * shortcuts, version history, password protection, embed fonts, digital
	 * signatures) - each routed to the same handler its File-tab card already
	 * uses, so nothing here is a second implementation. Which entries a host's
	 * customisation and a read-only deck allow is the shared
	 * `hiddenOverflowMenuEntries` (#1134, #1135).
	 */
	import {
		filterMenuEntries,
		hiddenOverflowMenuEntries,
		listenForPopupMenuDismiss,
	} from 'ooxml-ui/pptx';
	import type { OverflowMenuEntryId, ToolbarActionId } from 'ooxml-ui/pptx';

	import { useTranslator } from '../../../i18n/context';
	import type { ExportUiState } from '../../export/export-ui.svelte';
	import { useViewerCustomization } from '../../state/viewer-customization.svelte';

	const {
		exportUi,
		onsaveppsx,
		onsavepptm,
		onsaveppt,
		oninfo,
		ona11y,
		onshortcuts,
		onversionhistory,
		onprotect,
		onfonts,
		onsignatures,
		canEdit = true,
		hiddenActions,
		hasMacros = false,
	}: {
		exportUi: ExportUiState;
		onsaveppsx?: () => void;
		onsavepptm?: () => void;
		onsaveppt?: () => void;
		oninfo?: () => void;
		ona11y?: () => void;
		onshortcuts?: () => void;
		onversionhistory?: () => void;
		onprotect?: () => void;
		onfonts?: () => void;
		onsignatures?: () => void;
		/** The deck is editable; a read-only deck leaves out the commands that change the file. */
		canEdit?: boolean;
		/** The legacy `hiddenActions`; `export` there removes the export and Save As rows. */
		hiddenActions?: readonly ToolbarActionId[];
		/** Whether the open deck carries VBA; Save as .pptm is offered only then. */
		hasMacros?: boolean;
	} = $props();
	const t = useTranslator();

	let open = $state(false);
	// eslint-disable-next-line prefer-const
	let triggerEl: HTMLButtonElement | undefined = $state();
	let pos = $state<{ left: number; top: number } | null>(null);

	function sync(): void {
		if (!triggerEl) {
			return;
		}
		const rect = triggerEl.getBoundingClientRect();
		pos = { left: rect.right, top: rect.bottom };
	}

	// Escape closes the menu and gives focus back to the trigger (shared with every binding).
	$effect(() => {
		if (!open) {
			return;
		}
		return listenForPopupMenuDismiss(document, {
			onDismiss: () => (open = false),
			trigger: triggerEl,
		});
	});

	function toggle(): void {
		open = !open;
		if (open) {
			sync();
		}
	}

	function choose(action: () => void): void {
		open = false;
		action();
	}
	interface OverflowRow {
		id: OverflowMenuEntryId;
		label: string;
		run: (() => void) | undefined;
		/** Disabled while an export runs. */
		busy?: boolean;
		separatorBefore?: boolean;
	}
	// Host customisation (hidden dialogs, export formats, copy) and the edit state drop entries.
	const customization = useViewerCustomization();
	const rows = $derived.by((): OverflowRow[] => {
		const all: OverflowRow[] = [
			{
				id: 'png',
				label: t('pptx.export.pngCurrentSlide'),
				run: () => exportUi.runPng(),
				busy: true,
			},
			{
				id: 'pdf',
				label: t('pptx.export.pdfAllSlides'),
				run: () => void exportUi.runPdf(),
				busy: true,
			},
			{
				id: 'gif',
				label: t('pptx.export.gifAnimated'),
				run: () => void exportUi.runGif(),
				busy: true,
			},
			{
				id: 'video',
				label: t('pptx.export.webmVideo'),
				run: () => void exportUi.runVideo(),
				busy: true,
			},
			{ id: 'saveAsPpsx', label: t('pptx.file.saveAsPpsxTooltip'), run: onsaveppsx },
			{ id: 'saveAsPptm', label: t('pptx.file.saveAsPptmTooltip'), run: onsavepptm },
			{ id: 'saveAsPpt', label: t('pptx.file.saveAsPptTooltip'), run: onsaveppt },
			{
				id: 'print',
				label: t('pptx.print.title'),
				run: () => exportUi.runPrint(),
				separatorBefore: true,
			},
			{
				id: 'copyImage',
				label: t('pptx.file.copyImageTooltip'),
				run: () => exportUi.runCopyImage(),
				busy: true,
			},
			{
				id: 'documentProperties',
				label: t('pptx.ribbon.documentProperties'),
				run: oninfo,
				separatorBefore: true,
			},
			{ id: 'accessibilityCheck', label: t('pptx.ribbon.accessibilityCheck'), run: ona11y },
			{ id: 'keyboardShortcuts', label: t('pptx.settings.keyboardShortcuts'), run: onshortcuts },
			{ id: 'versionHistory', label: t('pptx.ribbon.versionHistory'), run: onversionhistory },
			{
				id: 'passwordProtection',
				label: t('pptx.security.protectPresentation'),
				run: onprotect,
				separatorBefore: true,
			},
			{ id: 'fontEmbedding', label: t('pptx.ribbon.embedFonts'), run: onfonts },
			{ id: 'digitalSignatures', label: t('pptx.viewer.digitalSignatures'), run: onsignatures },
		];
		const hidden = new Set<string>(
			hiddenOverflowMenuEntries(customization.resolved, { canEdit, hiddenActions, hasMacros }),
		);
		for (const row of all) {
			if (!row.run) {
				hidden.add(row.id);
			}
		}
		return filterMenuEntries(all, hidden);
	});
</script>

<svelte:window onresize={() => open && sync()} onscroll={() => open && sync()} />

{#if rows.length > 0}
	<div class="pptx-svelte-overflow">
		<button
			bind:this={triggerEl}
			type="button"
			class="pptx-svelte-overflow-trigger"
			class:pptx-svelte-overflow-open={open}
			aria-haspopup="menu"
			aria-expanded={open}
			title={t('pptx.ribbon.moreActions')}
			aria-label={t('pptx.ribbon.moreActions')}
			onclick={toggle}
		>
			<svg viewBox="0 0 16 16" aria-hidden="true">
				<circle cx="3" cy="8" r="1.3" fill="currentColor" />
				<circle cx="8" cy="8" r="1.3" fill="currentColor" />
				<circle cx="13" cy="8" r="1.3" fill="currentColor" />
			</svg>
		</button>
		{#if open}
			<button
				type="button"
				class="pptx-svelte-overflow-scrim"
				aria-label={t('pptx.overflow.closeMenu')}
				onclick={() => (open = false)}
			></button>
			<div
				class="pptx-svelte-overflow-menu"
				role="menu"
				style={pos ? `left:${pos.left}px;top:${pos.top}px` : 'visibility:hidden'}
			>
				{#each rows as row (row.id)}
					{#if row.separatorBefore}
						<div class="pptx-svelte-overflow-sep" aria-hidden="true"></div>
					{/if}
					<button
						type="button"
						role="menuitem"
						disabled={row.busy && exportUi.exporting}
						onclick={() => row.run && choose(row.run)}
					>
						{row.label}
					</button>
				{/each}
			</div>
		{/if}
	</div>
{/if}

<style>
	.pptx-svelte-overflow {
		position: relative;
		display: inline-flex;
	}

	.pptx-svelte-overflow-trigger {
		display: inline-flex;
		align-items: center;
		justify-content: center;
		min-width: 26px;
		height: 26px;
		border: none;
		border-radius: var(--pptx-radius, var(--office-radius, 4px));
		background: var(--pptx-muted, var(--office-surface, #f3f4f6));
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		cursor: pointer;
		font: inherit;
	}

	.pptx-svelte-overflow-trigger:hover:not(:disabled) {
		background: var(--pptx-accent, var(--office-selected, #e5e7eb));
		color: var(--pptx-accent-foreground, var(--office-foreground, #1f2937));
	}

	.pptx-svelte-overflow-open {
		background: var(--pptx-primary, var(--office-accent, #2563eb)) !important;
		color: #fff !important;
	}

	.pptx-svelte-overflow-trigger svg {
		width: 16px;
		height: 16px;
	}

	.pptx-svelte-overflow-scrim {
		position: fixed;
		inset: 0;
		z-index: 40;
		border: none;
		background: transparent;
		cursor: default;
	}

	.pptx-svelte-overflow-menu {
		position: fixed;
		z-index: 50;
		transform: translateX(-100%);
		display: flex;
		min-width: 176px;
		flex-direction: column;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: calc(var(--pptx-radius, var(--office-radius, 4px)) + 2px);
		background: var(--pptx-popover, var(--office-popover, var(--office-background, #ffffff)));
		color: var(
			--pptx-popover-foreground,
			var(--office-popover-foreground, var(--office-foreground, #1f2937))
		);
		padding: 4px;
		box-shadow:
			0 10px 15px -3px rgba(0, 0, 0, 0.35),
			0 4px 6px -4px rgba(0, 0, 0, 0.35);
	}

	.pptx-svelte-overflow-menu button {
		display: block;
		width: 100%;
		border: none;
		border-radius: var(--pptx-radius, var(--office-radius, 4px));
		background: transparent;
		color: inherit;
		padding: 6px 10px;
		text-align: left;
		font-family: inherit;
		font-size: 12px;
		cursor: pointer;
	}

	.pptx-svelte-overflow-menu button:hover:not(:disabled) {
		background: var(--pptx-accent, var(--office-selected, #e5e7eb));
		color: var(--pptx-accent-foreground, var(--office-foreground, #1f2937));
	}

	.pptx-svelte-overflow-menu button:disabled {
		opacity: 0.4;
		cursor: default;
	}

	.pptx-svelte-overflow-sep {
		height: 1px;
		margin: 4px 2px;
		background: color-mix(
			in srgb,
			var(--pptx-border, var(--office-border, #d1d5db)) 60%,
			transparent
		);
	}
</style>
