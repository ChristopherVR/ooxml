import type { VisioRoutePoint } from './connector-route';
import { pagePoint } from './edit-connector-world';
import type { VisioConnectorRoute } from './edit-connector-commands';
import { effectiveCells, effectiveNumber } from './edit-stencil-connector';
import { stencilCurveControls, stencilPath } from './edit-stencil-path';
import { transform } from './geometry';
import type { VisioMatrix } from './model';
import { fail } from './package-common';
import { attribute, children } from './sheet';

const NEAR = 1e-9;
/** Visio gives a run this close to level or plumb a box of its own, and draws it straight. */
const FLAT = 0.25;

/** Whether the points lie on the straight run between the first and the last. */
const flat = (points: readonly VisioRoutePoint[]): boolean => {
	const [a, b] = [points[0]!, points.at(-1)!];
	const [x, y] = [b.x - a.x, b.y - a.y];
	return points.every(
		(point) => Math.abs((point.x - a.x) * y - (point.y - a.y) * x) <= NEAR * Math.hypot(x, y),
	);
};

/**
 * The page points (a curve's control points) of a right-angle or curved connector that leaves a
 * turned or flipped group.
 *
 * Visio routes a connector in such a group along the page and stores its path in the group's
 * frame, so the route is already the one a connector on the page has. Ungrouping leaves every
 * shape where it is, and the route with it; the label goes to the middle of the path, upright, as
 * without a group (`__fixtures__/group-lines-native.json`). A right-angle route that does not run
 * along the page, a line jump and a curve of another form have no recorded answer and are refused.
 */
export function ungroupedRoute(
	connector: Element,
	group: VisioMatrix,
	route: VisioConnectorRoute,
	/** A connector of a master, whose writer takes a curve with a single corner too. */
	stencil: boolean,
): VisioRoutePoint[] {
	const refuse = (what: string): never =>
		fail(
			'UNSUPPORTED_GROUP_EDIT',
			`A rotated or flipped group that holds ${what} cannot be ungrouped yet.`,
		);
	const effective = effectiveCells(connector);
	const number = (name: string, fallback?: number) => effectiveNumber(effective, name, fallback);
	const width = number('Width'),
		height = number('Height');
	const curved = route === 'curved';
	if (
		!curved &&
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
		return refuse('a connector with line jumps');
	const path =
		(curved ? stencilCurveControls(connector, width, height) : undefined) ?? stencilPath(connector);
	if (
		!path ||
		(curved && path.length !== 4 && !(stencil && (path.length === 5 || path.length === 2)))
	)
		return refuse('a connector whose path is not known');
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
	if (curved) {
		const level = Math.min(Math.abs(last.x - begin.x), Math.abs(last.y - begin.y)) < FLAT;
		if (stencil && points.length === 4 && level && !flat(points))
			return refuse('a curved connector between ends that are almost level');
		return points;
	}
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
