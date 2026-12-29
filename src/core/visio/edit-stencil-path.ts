import type { VisioRoutePoint } from './connector-route';
import { executableCellFormula } from './cell-formula';
import {
	connectorCurveLine,
	connectorPolylinePoint,
	cornerCurveKnots,
} from './connector-curve-spans';
import {
	effectiveCells,
	effectiveRows,
	isFirstPath,
	stencilTemplate,
} from './edit-stencil-connector';
import { attribute, children } from './sheet';

const LITERAL = /^\s*NURBS\s*\(([-+\d.eE,\s]{1,1000})\)\s*$/i;

/** The type in effect of each row of a connector's route (its first path), by row index. */
export function stencilRowTypes(shape: Element): Map<number, string> | undefined {
	const types = new Map<number, string>();
	for (const source of [stencilTemplate(shape), shape]) {
		const sections = children(source, 'Section').filter(isFirstPath);
		if (sections.length > 1) return undefined;
		for (const row of children(sections[0], 'Row')) {
			const type = attribute(row, 'T');
			if (type) types.set(Number(attribute(row, 'IX')), type);
		}
	}
	return types;
}

/** A connector's local polyline. A row override can change the row type as well as its
 * coordinates, in particular when an instance adds bends to a relative master diagonal. */
export function stencilPath(shape: Element): VisioRoutePoint[] | undefined {
	const types = stencilRowTypes(shape);
	if (!types) return undefined;
	const own = effectiveCells(shape);
	const rows = effectiveRows(shape, 'Geometry');
	const path: VisioRoutePoint[] = [];
	for (const [index, row] of [...rows].sort(([a], [b]) => a - b)) {
		const type = types.get(index);
		// A saved jump's chord follows the underlying segment.
		if (!type || !['MoveTo', 'LineTo', 'RelMoveTo', 'RelLineTo', 'ArcTo'].includes(type))
			return undefined;
		const coordinate = (axis: 'X' | 'Y') => {
			const node = row.get(axis);
			const value = node?.hasAttribute('E') ? NaN : Number(attribute(node, 'V'));
			if (!type.startsWith('Rel')) return value;
			return value * Number(attribute(own.get(axis === 'X' ? 'Width' : 'Height'), 'V'));
		};
		const x = coordinate('X'),
			y = coordinate('Y');
		if (!Number.isFinite(x) || !Number.isFinite(y)) return undefined;
		path.push({ x, y });
	}
	return path.length >= 2 ? path : undefined;
}

/**
 * The control points of a curved connector in its own coordinates: one cubic of four controls, or
 * the five of a single corner with the knots Visio gives them. Those are the curves this editor
 * writes (`writeStencilConnector`), so any other one is undefined.
 */
export function stencilCurveControls(
	connector: Element,
	width: number,
	height: number,
): VisioRoutePoint[] | undefined {
	const types = stencilRowTypes(connector);
	const rows = [...effectiveRows(connector, 'Geometry')].sort(([a], [b]) => a - b);
	if (rows.length !== 2 || !types) return undefined;
	const [move, curve] = rows as [(typeof rows)[0], (typeof rows)[0]];
	if (
		!/^(Rel)?MoveTo$/.test(types.get(move[0]) ?? '') ||
		types.get(curve[0]) !== 'NURBSTo' ||
		rows.some(([, row]) => [...row.values()].some((cell) => cell.hasAttribute('E')))
	)
		return undefined;
	const number = ([, row]: (typeof rows)[0], name: string) =>
		Number(attribute(row.get(name), 'V') ?? NaN);
	const e = curve[1].get('E');
	const literal = LITERAL.exec(attribute(e, 'F') ?? attribute(e, 'V') ?? '')?.[1];
	const [last, degree, xType, yType, ...rest] = (literal ?? '').split(',').map(Number);
	if (
		degree !== 3 ||
		![xType, yType].every((type) => type === 0 || type === 1) ||
		(rest.length !== 8 && rest.length !== 12) ||
		number(curve, 'B') !== 1 ||
		number(curve, 'C') !== 0 ||
		number(curve, 'D') !== 1
	)
		return undefined;
	const scale = /^Rel/.test(types.get(move[0])!) ? [width, height] : [1, 1];
	const points = [{ x: number(move, 'X') * scale[0]!, y: number(move, 'Y') * scale[1]! }];
	for (let index = 0; index < rest.length; index += 4) {
		if (rest[index + 2] !== 0 || rest[index + 3] !== 1) return undefined;
		points.push({
			x: rest[index]! * (xType === 0 ? width : 1),
			y: rest[index + 1]! * (yType === 0 ? height : 1),
		});
	}
	points.push({ x: number(curve, 'X'), y: number(curve, 'Y') });
	if (!points.every(({ x, y }) => Number.isFinite(x) && Number.isFinite(y))) return undefined;
	if (points.length === 5) {
		// The curve's shape follows from how its one inner knot divides the range.
		const [inner, range] = cornerCurveKnots(points);
		if (!(Math.abs(number(curve, 'A') / last! - inner / range) < 1e-6)) return undefined;
	}
	return points;
}

/** Where a label sits on its connector, whichever way the connector runs. */
export interface StencilLabelPlace {
	/** The share of the line's length up to the label. */
	along: number;
	/** The label's distance from the line, positive on the right of its direction. */
	aside: number;
}

/**
 * The place of a connector's text, or undefined for one in the middle of the line and for one whose
 * formula puts it somewhere. Visio keeps both numbers when it lays the connector out again, on a
 * curve too (`routable-masters-native.json`).
 */
export function stencilLabelPlace(shape: Element): StencilLabelPlace | undefined {
	const own = effectiveCells(shape);
	const pins = ['TxtPinX', 'TxtPinY'].map((name) => own.get(name));
	if (
		pins.some(
			(node) =>
				!node ||
				node.hasAttribute('E') ||
				executableCellFormula(attribute(node, 'F')) !== undefined ||
				attribute(node, 'F') === 'Inh',
		)
	)
		return undefined;
	const [x, y] = pins.map((node) => Number(attribute(node, 'V'))) as [number, number];
	if (!Number.isFinite(x) || !Number.isFinite(y)) return undefined;
	const number = (name: string) => Number(attribute(own.get(name), 'V'));
	const controls = stencilCurveControls(shape, number('Width'), number('Height'));
	const old = controls ? connectorCurveLine(controls) : stencilPath(shape);
	if (!old) return undefined;
	let total = 0,
		best = Infinity,
		position = 0,
		aside = 0;
	for (let i = 1; i < old.length; i++) {
		const a = old[i - 1]!,
			b = old[i]!;
		const vx = b.x - a.x,
			vy = b.y - a.y;
		const length = Math.hypot(vx, vy);
		if (!length) continue;
		const t = Math.max(0, Math.min(1, ((x - a.x) * vx + (y - a.y) * vy) / (length * length)));
		const ox = x - a.x - t * vx,
			oy = y - a.y - t * vy;
		const distance = Math.hypot(ox, oy);
		if (distance < best) {
			best = distance;
			position = total + t * length;
			aside = (ox * vy - oy * vx) / length;
		}
		total += length;
	}
	if (!total || !Number.isFinite(total)) return undefined;
	const along = position / total;
	return Math.abs(along - 0.5) < 1e-6 && Math.abs(aside) < 1e-6 ? undefined : { along, aside };
}

/** The point of a label with that place on a new line. */
export function stencilLabelPoint(
	line: readonly VisioRoutePoint[],
	{ along, aside }: StencilLabelPlace,
): VisioRoutePoint {
	const { x, y, direction } = connectorPolylinePoint(line, along);
	return { x: x + direction.y * aside, y: y - direction.x * aside };
}
