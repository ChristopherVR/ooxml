// Its own module: only the effects need it, which are loaded on demand.
import type { AffineMatrix } from '../../geometry/affine';
import type { EffectPlacement } from 'ooxml-core/pptx/editor/render/effect-placement';
import type { SvgBox } from './svg-ink-bounds';

export {
	boxThrough,
	frameOnSlide,
	onOwnAxes,
	placementMatrix,
	type EffectFrame,
	type EffectPlacement,
} from 'ooxml-core/pptx/editor/render/effect-placement';

export const isPlaced = ({ scaleX, scaleY, skewX, skewY }: Omit<EffectPlacement, 'dx' | 'dy'>) =>
	(scaleX ?? 100_000) !== 100_000 || (scaleY ?? 100_000) !== 100_000 || !!skewX || !!skewY;

export const grown = (box: SvgBox, by: number): SvgBox => ({
	x: box.x - by,
	y: box.y - by,
	width: box.width + 2 * by,
	height: box.height + 2 * by,
});

/** A matrix as an SVG transform; `undefined` when it changes nothing. */
export function transformValue(matrix: AffineMatrix): string | undefined {
	const [a, b, c, d, e, f] = matrix.map((part) => +part.toFixed(5) || 0);
	if (b || c) return `matrix(${[a, b, c, d, e, f].join(' ')})`;
	const parts = [
		e || f ? `translate(${e} ${f})` : '',
		a !== 1 || d !== 1 ? `scale(${a} ${d})` : '',
	];
	return parts.filter(Boolean).join(' ') || undefined;
}
