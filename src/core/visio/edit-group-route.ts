import type { VisioRoutePoint } from './connector-route';
import { pagePoint } from './edit-connector-world';
import { effectiveCells, effectiveNumber } from './edit-stencil-connector';
import { stencilPath } from './edit-stencil-path';
import { transform } from './geometry';
import type { VisioMatrix } from './model';
import { fail } from './package-common';
import { attribute, children } from './sheet';

const NEAR = 1e-9;

/**
 * The page points of a right-angle connector that leaves a turned or flipped group.
 *
 * Visio routes a connector in such a group along the page and stores the bends in the group's
 * frame (`__fixtures__/group-internal-connector.json`, `turned`), so the route is already the one a
 * connector on the page has. Ungrouping leaves every shape where it is, and the route with it.
 * A route that does not run along the page, a curve, a line jump and a label (which a group turns
 * and the connector's own guarded angle cannot) have no recorded answer and are refused.
 */
export function ungroupedRoute(connector: Element, group: VisioMatrix): VisioRoutePoint[] {
	const refuse = (what: string): never =>
		fail(
			'UNSUPPORTED_GROUP_EDIT',
			`A rotated or flipped group that holds ${what} cannot be ungrouped yet.`,
		);
	if (children(connector, 'Text').some((text) => (text.textContent ?? '').trim()))
		return refuse('a bent connector with text');
	if (
		children(connector, 'Section')
			.filter((section) => attribute(section, 'N') === 'Geometry')
			.some((section) =>
				children(section, 'Row').some(
					(row) =>
						attribute(row, 'Del') !== '1' &&
						!/^(Rel)?(MoveTo|LineTo)$/.test(attribute(row, 'T') ?? 'LineTo'),
				),
			)
	)
		return refuse('a connector with curves or line jumps');
	const path = stencilPath(connector);
	if (!path) return refuse('a connector whose path is not known');
	const effective = effectiveCells(connector);
	const number = (name: string, fallback?: number) => effectiveNumber(effective, name, fallback);
	const width = number('Width'),
		height = number('Height');
	const own = transform(
		number('PinX'),
		number('PinY'),
		number('LocPinX', width / 2),
		number('LocPinY', height / 2),
		number('Angle', 0),
		number('FlipX', 0) !== 0,
		number('FlipY', 0) !== 0,
	);
	const points = path.map((point) => pagePoint(group, pagePoint(own, point)));
	const end = (name: 'Begin' | 'End') =>
		pagePoint(group, { x: number(`${name}X`), y: number(`${name}Y`) });
	const same = (a: VisioRoutePoint, b: VisioRoutePoint) =>
		Math.abs(a.x - b.x) < NEAR && Math.abs(a.y - b.y) < NEAR;
	const begin = end('Begin'),
		last = end('End');
	if (!same(points[0]!, begin) || !same(points.at(-1)!, last))
		return refuse('a connector that is drawn away from its ends');
	for (const [index, point] of points.entries()) {
		const before = points[index - 1];
		if (!before) continue;
		const level = Math.abs(point.y - before.y) < NEAR,
			plumb = Math.abs(point.x - before.x) < NEAR;
		if (!level && !plumb) return refuse('a connector whose bends do not run along the page');
		if (level) point.y = before.y;
		if (plumb) point.x = before.x;
	}
	return points;
}
