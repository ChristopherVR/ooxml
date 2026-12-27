import {
	composeVisioTransform,
	invertVisioTransform,
	readVisioTransform,
	VISIO_IDENTITY_TRANSFORM,
} from 'ooxml-core/visio/ui';
import { flattenSvgPath } from '../../../core/geometry/svg-path-flatten';

/** Whether a drawn path covers a point of its own coordinates: its fill, by its rule, or its line. */
export function covers(path: Element, x: number, y: number, rule = 'fill-rule'): boolean {
	let winding = 0,
		crossings = 0,
		near = Infinity;
	for (const outline of flattenSvgPath(path.getAttribute('d')!, 16))
		for (const [index, a] of outline.entries()) {
			const b = outline[(index + 1) % outline.length]!;
			const [dx, dy] = [b.x - a.x, b.y - a.y];
			if (index + 1 < outline.length || /Z\s*$/.test(path.getAttribute('d')!)) {
				const t = ((x - a.x) * dx + (y - a.y) * dy) / (dx * dx + dy * dy || 1);
				const at = Math.max(0, Math.min(1, t));
				near = Math.min(near, Math.hypot(a.x + dx * at - x, a.y + dy * at - y));
			}
			if (a.y <= y === b.y <= y || a.x + ((y - a.y) / dy) * dx <= x) continue;
			crossings++;
			winding += dy > 0 ? 1 : -1;
		}
	const line = path.getAttribute('stroke') ?? 'none';
	if (line !== 'none' && near <= Number(path.getAttribute('stroke-width')) / 2) return true;
	if (path.getAttribute('fill') === 'none') return false;
	return path.getAttribute(rule) === 'evenodd' ? crossings % 2 === 1 : winding !== 0;
}

/** The same for a point in the coordinates of `within`, which the path is somewhere inside. */
export function coversIn(within: Element, path: Element, x: number, y: number): boolean {
	let world = VISIO_IDENTITY_TRANSFORM;
	for (let node: Element = path; node !== within; node = node.parentElement!)
		world = composeVisioTransform(readVisioTransform(node.getAttribute('transform')), world);
	const [a, b, c, d, e, f] = invertVisioTransform(world)!;
	return covers(path, a * x + c * y + e, b * x + d * y + f);
}
