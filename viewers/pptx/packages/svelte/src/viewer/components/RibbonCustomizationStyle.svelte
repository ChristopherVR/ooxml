<script lang="ts">
	/**
	 * RibbonCustomizationStyle: the viewer's ONE `<style>` element for host
	 * ribbon-group / ribbon-control hiding. The rules come from shared's
	 * `ribbonCustomizationCss` (which validates every id against the catalogue,
	 * so a host string cannot inject CSS), scoped to this viewer's
	 * `data-pptx-ribbon-scope` token so two viewers on a page never hide each
	 * other's controls. Re-renders whenever the resolved customisation changes
	 * (the `customization` prop or an imperative `hideRibbonGroup(...)`). It also
	 * keeps the host's replacements for single controls (`ribbon.controls`)
	 * mounted beside the ones they replace.
	 */
	import {
		createRibbonControlRegionMount,
		RIBBON_SCOPE_ATTR,
		ribbonCustomizationCss,
	} from 'ooxml-ui/pptx';

	import { useViewerCustomization } from '../state/viewer-customization.svelte';
	import { useRegionBase } from '../state/viewer-regions';

	const { scope }: { scope: string } = $props();
	const custom = useViewerCustomization();
	const regionBase = useRegionBase();

	function controlRegions(node: HTMLElement): { destroy(): void } {
		const controls = createRibbonControlRegionMount();
		const root = node.closest<HTMLElement>(`[${RIBBON_SCOPE_ATTR}]`);
		$effect(() => controls.update(root, custom.resolved, regionBase?.()));
		return { destroy: () => controls.destroy() };
	}
</script>

<svelte:element this={'style'} data-pptx-ribbon-customization="" use:controlRegions
	>{ribbonCustomizationCss(custom.resolved, scope)}</svelte:element
>
