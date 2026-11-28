import { createPptxHostFonts } from 'ooxml-ui/pptx';
import type { HostFontsOption, PptxHostFonts } from 'ooxml-ui/pptx';
import { onDestroy, untrack } from 'svelte';

import { glyphOutlineFontCache, glyphOutlineFontsTick } from './glyph-outline-cache.svelte';

/**
 * One viewer's host `fonts` (the shared `createPptxHostFonts`): the controller the load passes to
 * `prepareDeckWebfonts` (the deck is shown once its faces are registered) and the PDF export to
 * `runPdfExport`, plus the loaded families the ribbon font pickers list first.
 */
export class ViewerHostFonts {
	/** Families the host supplied and that loaded. */
	families = $state.raw<readonly string[]>([]);
	readonly controller: PptxHostFonts;

	constructor() {
		this.controller = createPptxHostFonts({
			target: () => (typeof document === 'undefined' ? undefined : document.fonts),
			outlineCache: glyphOutlineFontCache,
			onChange: (families) => {
				this.families = families;
				// WordArt glyph layouts read the tick, so they trace the new faces' outlines.
				glyphOutlineFontsTick.value += 1;
			},
		});
	}
}

/**
 * Follow the host `fonts` prop: applied once synchronously (so the first load, started by an
 * effect after this, already waits for the faces), then on every change (the controller ignores
 * an equal list, so a parent that builds a new array each render costs nothing). The faces it
 * added are removed when the component is destroyed. Must run in a component script.
 */
export function useHostFonts(getFonts: () => HostFontsOption): ViewerHostFonts {
	const hostFonts = new ViewerHostFonts();
	void hostFonts.controller.update(untrack(getFonts));
	$effect.pre(() => {
		// Copied while tracked, so an entry pushed into a `$state` array is followed too.
		const fonts = getFonts();
		const entries = fonts ? [...fonts] : fonts;
		untrack(() => void hostFonts.controller.update(entries));
	});
	onDestroy(() => hostFonts.controller.dispose());
	return hostFonts;
}
