/**
 * Group- and control-level ribbon hiding for one viewer instance.
 *
 * The viewer root carries `data-pptx-ribbon-scope="<token>"` and renders one
 * `<style>` element ({@link RibbonCustomizationStyle}) whose text is the
 * shared `ribbonCustomizationCss(resolved, token)`, so the rules reach only
 * this viewer's ribbon and follow every customisation change. Which markup a
 * given id removes is decided in shared, from the `data-ribbon-group` /
 * `data-ribbon-control` tags the ribbon components carry.
 */
import {
	createRibbonControlRegionMount,
	RIBBON_SCOPE_ATTR,
	ribbonCustomizationCss,
} from 'ooxml-ui/pptx';
import type { ResolvedCustomization } from 'ooxml-ui/pptx';
import { computed, defineComponent, h, onBeforeUnmount, ref, watchEffect } from 'vue';
import type { ComputedRef, Ref } from 'vue';

import { useResolvedCustomization } from './useViewerCustomization';
import { useRegionBase } from './useViewerRegions';

let nextScope = 0;

export interface RibbonCustomizationScope {
	/** Spread onto the viewer root. */
	rootAttrs: Readonly<Record<typeof RIBBON_SCOPE_ATTR, string>>;
	/** The stylesheet text (empty when nothing is hidden). */
	css: ComputedRef<string>;
}

export function useRibbonCustomizationStyle(
	resolved: Ref<ResolvedCustomization>,
): RibbonCustomizationScope {
	nextScope += 1;
	const token = `pptx-vue-ribbon-${nextScope}`;
	return {
		rootAttrs: { [RIBBON_SCOPE_ATTR]: token },
		css: computed(() => ribbonCustomizationCss(resolved.value, token)),
	};
}

/**
 * Renders the scoped stylesheet. A render function because SFC templates
 * strip `<style>` tags. It also keeps the host's replacements for single
 * controls (`ribbon.controls`) mounted beside the ones they replace.
 */
export const RibbonCustomizationStyle = defineComponent({
	name: 'RibbonCustomizationStyle',
	props: { css: { type: String, required: true } },
	setup(props) {
		const style = ref<HTMLStyleElement>();
		const resolved = useResolvedCustomization();
		const base = useRegionBase();
		const controls = createRibbonControlRegionMount();
		watchEffect(
			() => {
				const root = style.value?.closest<HTMLElement>(`[${RIBBON_SCOPE_ATTR}]`);
				controls.update(root, resolved.value, base?.value);
			},
			{ flush: 'post' },
		);
		onBeforeUnmount(() => controls.destroy());
		return () => h('style', { ref: style, 'data-pptx-ribbon-customization': '' }, props.css);
	},
});
