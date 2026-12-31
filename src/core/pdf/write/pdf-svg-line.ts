/** How an SVG line ends, is dashed and carries arrowheads (`marker-start`, `marker-end`). */
import { composeAffine, type AffineMatrix } from '../../geometry/affine';
import { pathEnds, type PathSegment } from './pdf-path';
import { inherited, number, urlId } from './pdf-svg-style';

const numbers = (list: string | null) => (list ?? '').split(/[\s,]+/).map(Number);

/** The cap in PDF's numbers, and the dashes, none for a solid line. */
export function lineEnds(element: Element): { cap: number; dash: number[]; phase: number } {
	const lengths = numbers(inherited(element, 'stroke-dasharray')).filter(
		(value) => value >= 0 && value < Infinity,
	);
	// PDF counts the offset from 0, and SVG repeats an odd list of dashes.
	const period = lengths.reduce((sum, length) => sum + length, 0) * (lengths.length % 2 ? 2 : 1);
	const offset = number(inherited(element, 'stroke-dashoffset'));
	return {
		cap: ['round', 'square'].indexOf(inherited(element, 'stroke-linecap') ?? '') + 1,
		dash: period ? lengths : [],
		phase: period && ((offset % period) + period) % period,
	};
}

/** The markers at the ends of a path, with the matrix from their contents to the space of the path. */
export function placedMarkers(
	element: Element,
	segments: readonly PathSegment[],
	resolve: (id: string | undefined) => Element | undefined,
): { marker: Element; matrix: AffineMatrix }[] {
	const ends = pathEnds(segments);
	return (['start', 'end'] as const).flatMap((side) => {
		const marker = resolve(urlId(element.getAttribute(`marker-${side}`)));
		const at = ends[side];
		if (marker?.localName !== 'marker' || !at) return [];
		const [, , width = 3, height = 3] = numbers(marker.getAttribute('viewBox'));
		const size = (name: string, fallback?: number) => number(marker.getAttribute(name), fallback);
		const scale = Math.min(size('markerWidth', 3) / width, size('markerHeight', 3) / height);
		if (!(scale > 0 && scale < Infinity)) return [];
		const angle = at.angle + (side === 'start' ? Math.PI : 0);
		const cos = scale * Math.cos(angle),
			sin = scale * Math.sin(angle);
		return [
			{
				marker,
				matrix: composeAffine(
					[cos, sin, -sin, cos, at.x, at.y],
					[1, 0, 0, 1, -size('refX'), -size('refY')],
				),
			},
		];
	});
}
