import { createPptxHostFonts } from 'ooxml-ui/pptx';
import type { HostFontsOption, PptxHostFonts } from 'ooxml-ui/pptx';
import { onScopeDispose, shallowRef, toValue, watch } from 'vue';
import type { MaybeRefOrGetter, Ref } from 'vue';

import { glyphOutlineFontCache, glyphOutlineFontsTick } from '../utils/glyph-outline-cache';

export interface UseHostFontsResult {
	/**
	 * The viewer's one host-fonts controller: the load passes it to `prepareDeckWebfonts` (the
	 * deck is shown once its faces are registered) and the PDF export to `runPdfExport`.
	 */
	readonly controller: PptxHostFonts;
	/** Families the host supplied and that loaded; the ribbon font pickers list them first. */
	readonly families: Readonly<Ref<readonly string[]>>;
}

/**
 * `useHostFonts`: the host `fonts` prop, over the shared `createPptxHostFonts`.
 *
 * Applies the initial value at once (call it ahead of `useLoadContent`, so the first load
 * already waits for the faces), follows every change (an equal list is ignored by the
 * controller, so a parent that passes a new array each render costs nothing) and removes the
 * faces it added when the component's scope is disposed.
 *
 * @param fonts - Reactive source of the host `fonts` prop.
 */
export function useHostFonts(fonts: MaybeRefOrGetter<HostFontsOption>): UseHostFontsResult {
	const families = shallowRef<readonly string[]>([]);
	const controller = createPptxHostFonts({
		target: () => (typeof document === 'undefined' ? undefined : document.fonts),
		outlineCache: glyphOutlineFontCache,
		onChange: (next) => {
			families.value = next;
			// WordArt glyph layouts read the tick, so they trace the new faces' outlines.
			glyphOutlineFontsTick.value += 1;
		},
	});
	void controller.update(toValue(fonts));
	watch(
		() => toValue(fonts),
		(next) => {
			void controller.update(next);
		},
	);
	onScopeDispose(() => controller.dispose());
	return { controller, families };
}
