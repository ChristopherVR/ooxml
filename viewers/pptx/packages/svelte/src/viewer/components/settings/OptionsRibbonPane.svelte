<script lang="ts">
	/**
	 * Options > Customize Ribbon: the shared customizer for PowerPoint's tabs, plus the
	 * keyboard-shortcut reference PowerPoint keeps behind "Keyboard shortcuts: Customize".
	 */
	import type {
		RibbonLayout,
		RibbonLayoutChangeEvent,
		ToolbarActionId,
		ViewerOptions,
	} from 'ooxml-ui/pptx';
	import { buildRibbonCustomizerState, SHORTCUT_REFERENCE_ITEMS } from 'ooxml-ui/pptx';

	import { useTranslator } from '../../../i18n/context';

	const {
		options,
		hiddenActions,
		onlayoutchange,
	}: {
		options: ViewerOptions;
		/** The host's hidden actions: Customize Ribbon leaves the tabs among them out. */
		hiddenActions?: readonly ToolbarActionId[] | undefined;
		onlayoutchange: (layout: RibbonLayout) => void;
	} = $props();
	const t = useTranslator();
	const customizer = $derived(buildRibbonCustomizerState(options.ribbon, t, hiddenActions));
</script>

<div class="ribbon-pane">
	<section>
		<h3>{t('pptx.options.ribbon.tabsTitle')}</h3>
		<pptx-ui-ribbon-customizer
			state={customizer}
			onoffice-ribbon-layout={(event: Event) =>
				onlayoutchange((event as RibbonLayoutChangeEvent).detail.layout)
			}
		></pptx-ui-ribbon-customizer>
	</section>
	<section>
		<h3>{t('pptx.settings.keyboardShortcuts')}</h3>
		{#each SHORTCUT_REFERENCE_ITEMS as shortcut, index (shortcut.actionKey)}
			<p class="shortcut" class:stripe={index % 2 === 0}>
				<span>{t(shortcut.actionKey)}</span>
				<kbd>{shortcut.shortcut}</kbd>
			</p>
		{/each}
	</section>
</div>

<style>
	.ribbon-pane {
		display: flex;
		flex-direction: column;
		gap: 18px;
	}
	h3 {
		margin: 0 0 4px;
		border-bottom: 1px solid
			color-mix(in srgb, var(--pptx-border, var(--office-border, #d1d5db)) 60%, transparent);
		padding-bottom: 4px;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		font-size: 10.5px;
		font-weight: 700;
		letter-spacing: 0.05em;
		text-transform: uppercase;
	}
	.shortcut {
		display: flex;
		align-items: center;
		justify-content: space-between;
		gap: 12px;
		margin: 0;
		border-radius: 5px;
		padding: 7px 10px;
		font-size: 12px;
	}
	.stripe {
		background: var(--pptx-muted, var(--office-surface, #f3f4f6));
	}
	kbd {
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		font:
			11px ui-monospace,
			monospace;
		white-space: nowrap;
	}
</style>
