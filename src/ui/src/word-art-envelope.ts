/**
 * Bends WordArt that has just been drawn. The glyph envelope is loaded for the first drawing that
 * has a transform; until it arrives the letters follow the transform's path, and later drawings
 * are bent at once.
 */
type Envelope = typeof import('./text-warp/word-art-envelope');

let envelope: Envelope | undefined;
let loading: Promise<Envelope | undefined> | undefined;

/** Bends every transformed WordArt in `root` (or `root` itself); resolves when that is done. */
export async function bendWordArt(root: Element): Promise<void> {
	const selector = 'svg[data-word-art-envelope]';
	const found = [
		...(root.matches(selector) ? [root] : []),
		...root.querySelectorAll(selector),
	] as SVGSVGElement[];
	if (!found.length) return;
	if (!envelope) {
		loading ??= import('./text-warp/word-art-envelope').then(
			(module) => (envelope = module),
			() => {
				// Offline or a stale page: keep the letters on their path, and try again next time.
				loading = undefined;
				return undefined;
			},
		);
		if (!(await loading)) return;
	}
	for (const svg of found) envelope?.bendWordArtSvg(svg);
}
