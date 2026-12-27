import type { VisioMatrix } from '../model';
import { flattenPath, type Point2 } from '../solid-3d';

/**
 * The part of a filled path, moved by `m`, that lies where `a * x + b * y + c` is not negative, closed
 * along that line. Curves become polylines; `undefined` for data that cannot be read.
 */
export function cutVisioPath(
	path: string,
	[p, q, r, s, e, f]: VisioMatrix,
	[a, b, c]: readonly [number, number, number],
): string | undefined {
	return flattenPath(path)
		?.map(({ points }) => {
			const kept: Point2[] = [];
			const moved = points.map(({ x, y }) => ({ x: p * x + r * y + e, y: q * x + s * y + f }));
			let from = moved.at(-1)!;
			let was = a * from.x + b * from.y + c;
			for (const to of moved) {
				const is = a * to.x + b * to.y + c;
				if (was < 0 !== is < 0) {
					const t = was / (was - is);
					kept.push({ x: from.x + (to.x - from.x) * t, y: from.y + (to.y - from.y) * t });
				}
				if (is >= 0) kept.push(to);
				[from, was] = [to, is];
			}
			return kept.length ? `M ${kept.map(({ x, y }) => `${x} ${y}`).join(' L ')} Z` : '';
		})
		.join(' ');
}
