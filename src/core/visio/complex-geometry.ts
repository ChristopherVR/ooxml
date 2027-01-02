import { CURVE_OMITTED, MAX_CONTROLS, normalizedNurbs } from './nurbs';
import type { CurveWork } from './nurbs-flatten';
import type { PolylineBudget } from './polyline-budget';
import { number, type Report, type Row } from './sheet';

// Literal data only, never a ShapeSheet expression evaluator. Syntax and units:
// https://learn.microsoft.com/en-us/office/client-developer/visio/polyline-function
// https://learn.microsoft.com/en-us/office/client-developer/visio/nurbs-function
// https://learn.microsoft.com/en-us/office/vba/api/visio.page.drawnurbs
const MAX_TEXT = 65_536;
/** A polyline with more points than this is long: it has a budget of its own. */
const MAX_POINTS = 256;
/** A polyline costs one segment per vertex, and its text up to 48 characters with full digits. */
const MAX_VERTICES = 4096;
const MAX_POLYLINE_TEXT = 200_000;
/** Characters of a curve that take as long to read as one unit of its work. */
const TEXT_PER_WORK = 8;
// Keep digit runs separated by a required decimal point to avoid quadratic backtracking.
const numeric = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
type Point = { x: number; y: number };
type Control = Point & { weight: number };
const bounded = (n: number) => Number.isFinite(n) && Math.abs(n) <= 1e9;
const validPoint = (p: Point) => bounded(p.x) && bounded(p.y);
const command = (p: Point) => `L ${p.x === 0 ? 0 : p.x} ${p.y === 0 ? 0 : p.y}`;

/** Whether the text of a polyline has more than 256 points, without reading the rest of it. */
function isLong(text: string): boolean {
	let at = -1;
	for (let commas = 0; commas < 2 + MAX_POINTS * 2; commas++)
		if ((at = text.indexOf(',', at + 1)) < 0) return false;
	return true;
}

/** The text with the points of a row, if it has any. */
function pointText(row: Row): string | undefined {
	const cell = row.cells.get(row.type === 'NURBSTo' ? 'E' : 'A');
	// The value holds the points as Visio last worked them out. The formula may name other cells
	// (`Width*0.5`, `Controls.Row_1`), or be `Inh`; it is read only when there is no such value.
	return [cell?.value, cell?.formula].find((source) => source?.includes('('));
}

function literalData(row: Row, report: Report, budget?: PolylineBudget): number[] | undefined {
	const polyline = row.type === 'PolylineTo' || row.type === 'PolyLineTo';
	const text = pointText(row);
	const long = polyline && !!text && text.length <= MAX_POLYLINE_TEXT && isLong(text);
	if (!text || text.length > (long ? MAX_POLYLINE_TEXT : MAX_TEXT)) {
		report(
			'invalid-geometry',
			'Missing or oversized literal geometry data; its geometry section was omitted.',
		);
		return;
	}
	// A drawing with too many gets one notice for all of them (`parser.ts`).
	if (long && budget && !budget.read(text.length)) {
		budget.omit();
		return;
	}
	const name = polyline ? 'POLYLINE' : 'NURBS';
	const match = new RegExp(`^\\s*${name}\\s*\\(([^()]*)\\)\\s*$`, 'i').exec(text);
	const invalid = () =>
		report(
			'unsupported-geometry-formula',
			`${name} accepts only comma-separated numeric literals; references, units, expressions and nested functions are unsupported.`,
		);
	if (!match) {
		invalid();
		return;
	}
	// The text bound applies before regex/split allocation; limit arguments as well.
	const tokens = match[1]!.split(',');
	if (tokens.length > (polyline ? 2 + MAX_VERTICES * 2 : 4 + MAX_CONTROLS * 4)) {
		report(
			'geometry-limit',
			'Literal geometry exceeds the bounded control-point count; its geometry section was omitted.',
		);
		return;
	}
	if (long && budget && !budget.admit((tokens.length - 2) / 2)) {
		budget.omit();
		return;
	}
	const values: number[] = [];
	for (const token of tokens) {
		const trimmed = token.trim();
		if (!numeric.test(trimmed)) {
			invalid();
			return;
		}
		const value = Number(trimmed);
		if (!bounded(value)) {
			report(
				'invalid-geometry',
				'Literal geometry contains an out-of-range number; its geometry section was omitted.',
			);
			return;
		}
		values.push(value);
	}
	return values;
}

/**
 * Handles literal PolyLineTo/NURBSTo rows. Every emitted segment consumes the caller's budget, except
 * those of a long polyline, which `polylines` counts.
 */
export function geometryRow(
	row: Row,
	startX: number,
	startY: number,
	width: number,
	height: number,
	report: Report,
	consume: () => void,
	consumeWork: CurveWork = () => {},
	polylines?: PolylineBudget,
	/** Whether a line or curve ends where this row starts, and not a MoveTo. */
	joined = false,
): string | undefined {
	if (row.type !== 'PolylineTo' && row.type !== 'PolyLineTo' && row.type !== 'NURBSTo') return;
	// A curve in a master is read again for each shape that uses it, so its text is work too.
	const text = row.type === 'NURBSTo' ? (pointText(row)?.length ?? 0) : 0;
	if (text && consumeWork(Math.ceil(text / TEXT_PER_WORK)) === false) {
		report('geometry-limit', CURVE_OMITTED);
		return;
	}
	const values = literalData(row, report, polylines);
	if (!values) return;
	const invalid = (message: string) => {
		report('invalid-geometry', `${message}; its geometry section was omitted.`);
		return undefined;
	};
	const read = (name: string) =>
		(row.cells.get(name)?.value?.length ?? 0) > 128 ? NaN : number(row.cells, name, NaN, report);
	const end = { x: read('X'), y: read('Y') };
	if (
		!validPoint(end) ||
		!validPoint({ x: startX, y: startY }) ||
		!bounded(width) ||
		!bounded(height)
	)
		return invalid('Invalid geometry coordinates or dimensions');
	const polyline = row.type === 'PolylineTo' || row.type === 'PolyLineTo';
	const offset = polyline ? 2 : 4,
		stride = polyline ? 2 : 4;
	if (!polyline && values.length === offset) {
		// Two control points: Visio 16 draws a straight line whatever the degree.
		consume();
		return command(end);
	}
	if (values.length < offset + stride || (values.length - offset) % stride)
		return invalid('Malformed literal geometry argument count');
	const count = (values.length - offset) / stride;
	if (!polyline && count + 2 > MAX_CONTROLS)
		return invalid(`Literal geometry exceeds ${MAX_CONTROLS} control points`);
	const xType = values[offset - 2]!,
		yType = values[offset - 1]!;
	if ((xType !== 0 && xType !== 1) || (yType !== 0 && yType !== 1))
		return invalid('Geometry coordinate types must be 0 (relative) or 1 (local)');
	const points: Point[] = [];
	for (let i = offset; i < values.length; i += stride) {
		const p = {
			x: values[i]! * (xType === 0 ? width : 1),
			y: values[i + 1]! * (yType === 0 ? height : 1),
		};
		if (!validPoint(p)) return invalid('Scaled geometry coordinates are out of range');
		points.push(p);
	}
	if (polyline) {
		// The row's cached X/Y is the final vertex; formula vertices precede it.
		if (points[points.length - 1]!.x !== end.x || points[points.length - 1]!.y !== end.y)
			points.push(end);
		if (points.length > MAX_VERTICES)
			return invalid(`Literal geometry exceeds ${MAX_VERTICES} vertices`);
		if (!polylines || count <= MAX_POINTS) for (const _ of points) consume();
		return points.map(command).join(' ');
	}
	const degree = values[1]!;
	if (!Number.isInteger(degree) || degree < 1 || degree > 25 || points.length + 2 <= degree)
		return invalid('NURBS requires degree 1 to 25 and more control points than its degree');
	const knots = [read('C')],
		controls: Control[] = [{ x: startX, y: startY, weight: read('D') }];
	for (let i = 0; i < points.length; i++) {
		knots.push(values[offset + i * stride + 2]!);
		controls.push({ ...points[i]!, weight: values[offset + i * stride + 3]! });
	}
	controls.push({ ...end, weight: read('B') });
	knots.push(read('A'), values[0]!);
	return normalizedNurbs(
		controls,
		knots,
		degree,
		report,
		consume,
		'NURBSTo',
		consumeWork,
		joined ? controls[0] : undefined,
	);
}
