/**
 * The part of replaced ribbon controls every binding keeps: it hands the latest
 * state to `ribbon-control-regions.ts`, which it loads when a host first
 * replaces a control. Until then, and if that load fails, the built-in shows.
 *
 * @module render/customization/ribbon-control-regions-mount
 */
import type { ResolvedCustomization } from './customization-resolve';
import type { AttachedRibbonControls } from './ribbon-control-regions';
import type { RibbonControlRegionBase } from './ribbon-control-regions-types';

export interface RibbonControlRegionMount {
	/** Call on every change of the viewer's state. Without a root or a base it does nothing. */
	update(
		root: HTMLElement | null | undefined,
		resolved: ResolvedCustomization,
		base: RibbonControlRegionBase | undefined,
	): void;
	destroy(): void;
}

export function createRibbonControlRegionMount(): RibbonControlRegionMount {
	let module: typeof import('./ribbon-control-regions') | undefined;
	let loading = false;
	let destroyed = false;
	let attached: { root: HTMLElement; controls: AttachedRibbonControls } | undefined;
	let latest: Parameters<RibbonControlRegionMount['update']> | undefined;

	function flush(): void {
		const [root, resolved, base] = latest ?? [];
		if (destroyed || !module || !root || !resolved || !base) {
			return;
		}
		if (attached?.root !== root) {
			attached?.controls.destroy();
			attached = { root, controls: module.attachRibbonControlRegions(root) };
		}
		attached.controls.update(resolved.ribbonControls, base);
	}

	return {
		update(root, resolved, base) {
			latest = [root, resolved, base];
			if (module) {
				flush();
			} else if (resolved.ribbonControls.size > 0 && !loading) {
				loading = true;
				void import('./ribbon-control-regions').then(
					(loaded) => {
						module = loaded;
						flush();
					},
					(error: unknown) => {
						loading = false;
						console.error('[pptx-viewer] Replaced ribbon controls did not load:', error);
					},
				);
			}
		},
		destroy() {
			destroyed = true;
			latest = undefined;
			attached?.controls.destroy();
			attached = undefined;
		},
	};
}
