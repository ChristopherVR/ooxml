/**
 * Group- and control-level ribbon hiding for one viewer instance.
 *
 * The viewer root carries `data-pptx-ribbon-scope="<token>"` and this
 * component renders the ONE `<style>` element whose rules (built by the
 * shared `ribbonCustomizationCss`) hide every `data-ribbon-group` /
 * `data-ribbon-control` the host named, confined to that root so a second
 * viewer on the page is untouched. It also keeps the host's replacements for
 * single controls (`ribbon.controls`) mounted beside the ones they replace.
 */
import type { ResolvedCustomization } from 'ooxml-ui/pptx';
import {
	createRibbonControlRegionMount,
	RIBBON_SCOPE_ATTR,
	ribbonCustomizationCss,
} from 'ooxml-ui/pptx';
import type { RibbonControlRegionMount } from 'ooxml-ui/pptx';
import React, { useContext, useId, useLayoutEffect, useMemo, useRef } from 'react';

import { ViewerRegionBaseContext } from './ViewerRegion';

/**
 * A per-instance scope token. `useId` output carries punctuation (`:r1:`,
 * `«r1»`) that the shared scope validator rejects, so only the word
 * characters are kept; they are still unique per instance.
 */
export function useRibbonScopeToken(): string {
	const id = useId();
	return `pptx-ribbon-${id.replace(/[^\w-]/gu, '')}`;
}

export interface RibbonCustomizationStyleProps {
	resolved: ResolvedCustomization;
	scope: string;
}

export function RibbonCustomizationStyle({
	resolved,
	scope,
}: RibbonCustomizationStyleProps): React.ReactElement {
	const css = useMemo(() => ribbonCustomizationCss(resolved, scope), [resolved, scope]);
	const base = useContext(ViewerRegionBaseContext);
	const styleRef = useRef<HTMLStyleElement>(null);
	const controlsRef = useRef<RibbonControlRegionMount | null>(null);
	useLayoutEffect(() => {
		const controls = createRibbonControlRegionMount();
		controlsRef.current = controls;
		return () => controls.destroy();
	}, []);
	useLayoutEffect(() => {
		const root = styleRef.current?.closest<HTMLElement>(`[${RIBBON_SCOPE_ATTR}]`);
		controlsRef.current?.update(root, resolved, base ?? undefined);
	}, [resolved, base]);
	return (
		<style ref={styleRef} data-pptx-ribbon-customization=''>
			{css}
		</style>
	);
}
