/**
 * Bends WordArt that has just been drawn. The glyph envelope is loaded for the first drawing that
 * has a transform; until it arrives the letters follow the transform's path, and later drawings
 * are bent at once.
 */
import { lazyModule } from './lazy-module';

const withEnvelope = lazyModule(() => import('./text-warp/word-art-envelope'));

/** Bends every transformed WordArt in `root` (or `root` itself); resolves when that is done. */
export async function bendWordArt(root: Element): Promise<void> {
	const selector = 'svg[data-word-art-envelope]';
	const found = [
		...(root.matches(selector) ? [root] : []),
		...root.querySelectorAll(selector),
	] as SVGSVGElement[];
	if (found.length)
		await withEnvelope(({ bendWordArtSvg }) => {
			for (const svg of found) bendWordArtSvg(svg);
		});
}
