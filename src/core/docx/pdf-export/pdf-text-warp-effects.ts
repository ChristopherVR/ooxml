/** The existing WordArt effects, applied to the same bent outlines or positioned letters. */
import {
	wordArtGlowGeometry,
	wordArtRgb,
	wordArtShadowGeometry,
	type WordArtShadowGeometry,
	type WordArtStyle,
} from '../../drawingml/index';
import { drawBlurredSilhouette, type SilhouettePart } from '../../pdf/write/pdf-blur-mask';
import type { PathSegment } from '../../pdf/write/pdf-path';
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import { rgb } from './pdf-word-art-geometry';
import { wordArtSoftCopies } from './pdf-soft-copies';

export type WarpedRunPaint =
	| { segments: PathSegment[] }
	| {
			letters: (
				page: PdfVectorPage,
				fill?: (space: [number, number, number, number, number, number]) => void,
			) => void;
	  };

export function paintWarpEffects(
	page: PdfVectorPage,
	runs: readonly WarpedRunPaint[],
	style: WordArtStyle,
	outlinePx = 1,
): void {
	const outline = wordArtRgb(style.outline) ? outlinePx : undefined;
	const blur = (effect: WordArtShadowGeometry) => {
		const color = rgb(effect.color);
		const parts = runs.flatMap<SilhouettePart>((run) =>
			'segments' in run && run.segments.length
				? [
						{
							segments: run.segments,
							fill: 'nonzero',
							matrix: [1, 0, 0, 1, effect.dx, effect.dy],
							...(outline !== undefined ? { stroke: outline } : {}),
						},
					]
				: [],
		);
		if (parts.length) drawBlurredSilhouette(page, parts, effect.blur / 2, color, effect.opacity);
		const standard = runs.filter((run) => 'letters' in run);
		if (standard.length)
			wordArtSoftCopies(page, effect, (dx, dy) => {
				page.save();
				page.concat([1, 0, 0, 1, dx, dy]);
				page.fillColor(color.r, color.g, color.b);
				for (const run of standard) run.letters(page);
				page.restore();
			});
	};
	const glow = wordArtGlowGeometry(style);
	if (glow) blur({ color: glow.color, dx: 0, dy: 0, blur: glow.radius, opacity: glow.opacity });
	const shadow = wordArtShadowGeometry(style);
	if (shadow) blur(shadow);
}
