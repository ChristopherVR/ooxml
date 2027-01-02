import { executableCellFormula } from './cell-formula';
import type { VisioRoutePoint } from './connector-route';
import type { End } from './edit-connector-layout';
import { inchTagged } from './edit-instance-checks';
import {
	cacheText,
	recalculateInstanceCaches,
	type InstanceCacheWrite,
} from './edit-instance-recalculate';
import {
	instanceSheet,
	writeInstanceCell,
	effectiveFormula,
	effectiveNode,
	type InstanceCell,
	type InstanceSheet,
} from './edit-instance-sheet';
import {
	effectiveCells,
	effectiveNumber,
	isStencilConnector,
	isDynamicConnectorMaster,
	isRoutedConnectorMaster,
	proveStencilConnector,
	stencilTemplate,
} from './edit-stencil-connector';
import { assertNoStencilDependents } from './edit-stencil-connector-layout';
import { pagePoint } from './edit-connector-world';
import { transform } from './geometry';
import type { VisioMatrix } from './model';
import { fail, VisioPackageError } from './package-common';
import { attribute } from './sheet';
import { visioFormulaCachedValue } from './formula';

/**
 * Straight one-dimensional stencil shapes that are not Visio's Dynamic connector: the line and
 * arrow masters of the Connectors, Annotations and Arrows stencils. Their transform follows the
 * ends by the master's own formulas, in one of two forms:
 *
 * - a box: `Width=GUARD(EndX-BeginX)`, `Height=GUARD(ABS(EndY-BeginY))` and a flip flag, with the
 *   path running from the box's corner to the opposite one;
 * - a rotated run: `Width=SQRT((EndX-BeginX)^2+(EndY-BeginY)^2)`, `Angle=ATAN2(EndY-BeginY,EndX-BeginX)`
 *   and a path along the run.
 *
 * Nothing here is keyed to those two forms: the instance is recalculated from its master's
 * formulas (`recalculateInstanceCaches`) and the result is accepted only if its transform puts
 * the path's two ends back on the connector's ends, so a master laid out any other way is
 * refused instead of being redrawn wrongly. The saved cells are the refreshed `F="Inh"` caches
 * Visio writes (recorded with `scripts/office/visio/record-visio-stencil-line.ps1`).
 */
export const STENCIL_LINE_FORM =
	"This connector comes from a stencil and its ends do not move its drawing by the master's own formulas, so it cannot be rerouted here; it and the shapes glued to it cannot be moved or resized.";

export const refuseStencilLine = (): never => fail('UNSUPPORTED_GEOMETRY_EDIT', STENCIL_LINE_FORM);
const refuse = refuseStencilLine;
const format = (value: number) => String(Object.is(value, -0) ? 0 : value);
const near = (a: number, b: number) =>
	Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
const NAMES = { begin: ['BeginX', 'BeginY'], end: ['EndX', 'EndY'] } as const;

/** A registered stencil instance of a 1-D master that is not Visio's Dynamic connector. */
export function isStencilLine(shape: Element | undefined): boolean {
	const template = stencilTemplate(shape);
	return !!shape && !!template && isStencilConnector(shape) && !isDynamicConnectorMaster(template);
}

/** A stencil line that is drawn by its master's formulas, not along a route. */
export function isFormulaLine(shape: Element | undefined): boolean {
	return isStencilLine(shape) && !isRoutedConnectorMaster(stencilTemplate(shape)!);
}

/** Whether Visio leaves a line to its formulas: it is not one that it routes (ObjType 0). */
const isPlainLine = (shape: Element): boolean =>
	effectiveNumber(effectiveCells(shape), 'ObjType', 0) === 0;

/** Prove the instance can be recalculated from its master and follows its ends at all. */
export function proveStencilLine(shape: Element): InstanceSheet {
	const template = stencilTemplate(shape);
	if (!template) return refuse();
	let sheet: InstanceSheet;
	try {
		sheet = instanceSheet(shape, template);
	} catch (error) {
		if (error instanceof VisioPackageError && error.code === 'UNSUPPORTED_INSTANCE_EDIT')
			return refuse();
		throw error;
	}
	for (const name of ['pinx', 'piny', 'width', 'beginx', 'beginy', 'endx', 'endy'])
		if (!sheet.byName.has(name)) return refuse();
	// The transform has to be computed from the ends, not drawn once and left. A line that Visio does
	// not route stays where its constants put it.
	if (!isPlainLine(shape))
		for (const name of ['pinx', 'piny', 'width'] as const) {
			const cell = sheet.byName.get(name)!;
			const source =
				cell.local && attribute(cell.local, 'F') !== 'Inh' ? cell.local : cell.inherited;
			if (!executableCellFormula(attribute(source, 'F'))) return refuse();
		}
	return sheet;
}

/** The vertices of the shape's path in local coordinates, with every recalculated value applied. */
function pathVertices(
	sheet: InstanceSheet,
	width: number,
	height: number,
	writes: readonly { cell: InstanceCell; value: number }[],
): VisioRoutePoint[] {
	const rows = new Map<Element, { x?: number; y?: number; relative: boolean }>();
	for (const item of sheet.cells) {
		if (item.section?.name !== 'Geometry' || !item.row || (item.name !== 'X' && item.name !== 'Y'))
			continue;
		const written = writes.find((write) => write.cell === item);
		let number: number;
		if (written) number = written.value;
		else {
			const node = effectiveNode(item);
			if (!node || node.hasAttribute('E')) return refuse();
			try {
				number = visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U')).value;
			} catch {
				return refuse();
			}
		}
		const entry = rows.get(item.row) ?? { relative: item.relative };
		entry[item.name === 'X' ? 'x' : 'y'] = number;
		rows.set(item.row, entry);
	}
	return [...rows.values()]
		.filter((entry) => entry.x !== undefined && entry.y !== undefined)
		.map((entry) =>
			entry.relative ? { x: entry.x! * width, y: entry.y! * height } : { x: entry.x!, y: entry.y! },
		);
}

/**
 * A drawing of several paths beside the run (a double line, a pipe) that no path joins to the
 * ends themselves. Visio draws it by the master's formulas alone, so it follows its ends when each
 * point is a fraction, a zero or a formula, and the drawing spans the run from one end to the
 * other. A shape Visio routes (ObjType 2) is left out: what its routing does to further paths is
 * not known.
 */
function drawnBesideRun(
	sheet: InstanceSheet,
	vertices: readonly VisioRoutePoint[],
	{ begin, end }: Readonly<Record<End, VisioRoutePoint>>,
): boolean {
	const points = sheet.cells.filter(
		(item) => item.section?.name === 'Geometry' && item.row && ['X', 'Y'].includes(item.name),
	);
	const type = sheet.byName.get('objtype');
	if (
		(type && Number(attribute(effectiveNode(type), 'V')) === 2) ||
		new Set(points.map((item) => item.section!.index ?? '0')).size < 2 ||
		points.some(
			(item) =>
				!item.relative &&
				!effectiveFormula(item) &&
				Number(attribute(effectiveNode(item), 'V')) !== 0,
		)
	)
		return false;
	const run = { x: end.x - begin.x, y: end.y - begin.y };
	const length = run.x * run.x + run.y * run.y;
	if (!length) return false;
	const along = vertices.map(
		(point) => ((point.x - begin.x) * run.x + (point.y - begin.y) * run.y) / length,
	);
	return along.some((place) => near(place, 0)) && along.some((place) => near(place, 1));
}

/** A stencil line recalculated for two ends by its master's formulas, before anything is written. */
export interface RecalculatedStencilLine {
	sheet: InstanceSheet;
	width: number;
	height: number;
	/** Local to parent coordinates at the new ends. */
	matrix: VisioMatrix;
	writes: readonly InstanceCacheWrite[];
	/** Save the new ends and the recalculated cells `keep` admits. */
	apply(keep?: (write: InstanceCacheWrite) => boolean): void;
}

export function recalculateStencilLine(
	root: Element,
	shape: Element,
	ends: Readonly<Record<End, VisioRoutePoint>>,
	check: () => void,
	/** The ends keep their place on the page, so a lock on them does not apply. */
	inPlace = false,
): RecalculatedStencilLine {
	const sheet = proveStencilLine(shape);
	const effective = effectiveCells(shape);
	const cell = (name: string) => sheet.byName.get(name.toLowerCase());
	const number = (name: string, fallback: number): number => {
		const item = cell(name);
		const node = item && effectiveNode(item);
		if (!node) return fallback;
		if (node.hasAttribute('E')) return refuse();
		try {
			return visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U')).value;
		} catch {
			return refuse();
		}
	};
	const overrides = new Map<InstanceCell, number>();
	for (const end of ['begin', 'end'] as const) {
		const [x, y] = NAMES[end];
		const point = ends[end];
		if (
			!inPlace &&
			(!near(number(x, point.x), point.x) || !near(number(y, point.y), point.y)) &&
			effectiveNumber(effective, end === 'begin' ? 'LockBegin' : 'LockEnd', 0) !== 0
		)
			fail('EDIT_PROTECTED_CELL', 'This connector is protected against moving its ends.');
		overrides.set(cell(x)!, point.x);
		overrides.set(cell(y)!, point.y);
	}
	assertNoStencilDependents(root, shape, check);
	const { writes } = recalculateInstanceCaches(sheet, overrides, check);
	const after = (name: string, fallback: number): number => {
		const written = writes.find((write) => write.cell === cell(name));
		return written ? written.value : number(name, fallback);
	};
	const width = after('Width', 0),
		height = after('Height', 0);
	const matrix = transform(
		after('PinX', 0),
		after('PinY', 0),
		after('LocPinX', width / 2),
		after('LocPinY', height / 2),
		after('Angle', 0),
		after('FlipX', 0) !== 0,
		after('FlipY', 0) !== 0,
	);
	return {
		sheet,
		width,
		height,
		matrix,
		writes,
		apply: (keep = () => true) => applyLineWrites(sheet, overrides, writes.filter(keep), check),
	};
}

/** Where the line's path runs in its parent's coordinates, or as the page draws it with `frame`. */
export function stencilLinePath(shape: Element, frame?: VisioMatrix): readonly VisioRoutePoint[] {
	const sheet = proveStencilLine(shape);
	const effective = effectiveCells(shape);
	const number = (name: string, fallback?: number) => effectiveNumber(effective, name, fallback);
	const width = number('Width'),
		height = number('Height', 0);
	const own = transform(
		number('PinX'),
		number('PinY'),
		number('LocPinX', width / 2),
		number('LocPinY', height / 2),
		number('Angle', 0),
		number('FlipX', 0) !== 0,
		number('FlipY', 0) !== 0,
	);
	return pathVertices(sheet, width, height, []).map((point) => {
		const inner = pagePoint(own, point);
		return frame ? pagePoint(frame, inner) : inner;
	});
}

/** Refuse a line that would be drawn anywhere but along `expected`. */
export function assertStencilLinePath(shape: Element, expected: readonly VisioRoutePoint[]): void {
	const path = stencilLinePath(shape);
	if (
		path.length !== expected.length ||
		path.some((point, i) => !near(point.x, expected[i]!.x) || !near(point.y, expected[i]!.y))
	)
		fail(
			'UNSUPPORTED_GROUP_EDIT',
			'A line of a stencil would be drawn differently outside its place in the drawing.',
		);
}

/**
 * Carry a stencil line into or out of a group that is neither turned nor flipped. Its ends are
 * points of the sheet it sits in, so they shift with that sheet's origin; the rest is computed
 * again by its master's formulas and has to draw the same path in the same place.
 */
export function shiftStencilLine(
	root: Element,
	shape: Element,
	dx: number,
	dy: number,
	check: () => void,
): void {
	const before = stencilLinePath(shape);
	const effective = effectiveCells(shape);
	const shifted = (value: number, by: number) => {
		const sum = value + by;
		return Math.abs(sum) < 1e-12 ? 0 : sum;
	};
	const at = (end: End): VisioRoutePoint => {
		const [x, y] = NAMES[end];
		return {
			x: shifted(effectiveNumber(effective, x), dx),
			y: shifted(effectiveNumber(effective, y), dy),
		};
	};
	recalculateStencilLine(root, shape, { begin: at('begin'), end: at('end') }, check, true).apply();
	assertStencilLinePath(
		shape,
		before.map(({ x, y }) => ({ x: x + dx, y: y + dy })),
	);
}

/** Lay a stencil line out between two points, the way Visio saves it after a glued shape moves. */
export function layoutStencilLine(
	root: Element,
	pageId: string,
	shape: Element,
	ends: Readonly<Record<End, VisioRoutePoint>>,
	check: () => void,
	/** No end is glued to a whole shape, which Visio does only for lines that it routes. */
	placed = false,
): readonly string[] {
	const { sheet, width, height, matrix, writes, apply } = recalculateStencilLine(
		root,
		shape,
		ends,
		check,
	);
	if (placed && isPlainLine(shape)) {
		// Visio computes such a line by its formulas alone and leaves constants as they are, also where
		// that draws it away from its ends (`line-masters-native.json`).
		apply();
		return [pageId];
	}
	// The drawing's two ends have to land on the connector's ends, in either orientation of its box.
	const at = (x: number, y: number) => ({
		x: matrix[0] * x + matrix[2] * y + matrix[4],
		y: matrix[1] * x + matrix[3] * y + matrix[5],
	});
	const lands = (from: VisioRoutePoint, to: VisioRoutePoint) =>
		near(from.x, ends.begin.x) &&
		near(from.y, ends.begin.y) &&
		near(to.x, ends.end.x) &&
		near(to.y, ends.end.y);
	if (
		![
			[at(0, 0), at(width, height)],
			[at(0, height / 2), at(width, height / 2)],
			[at(0, height), at(width, 0)],
		].some(([from, to]) => lands(from!, to!))
	)
		refuse();
	// And the drawn path has to reach them: a path of constants would be left where it was.
	const vertices = pathVertices(sheet, width, height, writes).map((point) => at(point.x, point.y));
	const reaches = (end: VisioRoutePoint) =>
		vertices.some((point) => near(point.x, end.x) && near(point.y, end.y));
	if (
		vertices.length < 2 ||
		((!reaches(ends.begin) || !reaches(ends.end)) && !drawnBesideRun(sheet, vertices, ends))
	)
		refuse();
	apply();
	return [pageId];
}

/** The ends keep their glue formulas and take the new values; what follows them is refreshed. */
function applyLineWrites(
	sheet: InstanceSheet,
	overrides: ReadonlyMap<InstanceCell, number>,
	writes: readonly InstanceCacheWrite[],
	check: () => void,
): void {
	for (const [item, value] of overrides) {
		const node = item.local;
		if (node) {
			node.setAttribute('V', format(value));
			node.removeAttribute('E');
		} else writeInstanceCell(sheet, item, format(value), { unit: 'IN' });
	}
	for (const write of writes) {
		check();
		const own = write.cell.local;
		if (own && executableCellFormula(attribute(own, 'F'))) {
			own.setAttribute('V', cacheText(write));
			own.removeAttribute('E');
			continue;
		}
		const base = write.cell.inherited;
		const baseValue =
			base?.hasAttribute('V') && !base.hasAttribute('E') ? Number(attribute(base, 'V')) : NaN;
		if (own && attribute(own, 'F') === 'Inh' && near(baseValue, write.value)) {
			// Visio drops a refreshed cache that has come back to the master's own value.
			own.parentNode?.removeChild(own);
			continue;
		}
		if (!own && near(baseValue, write.value)) continue;
		writeInstanceCell(write.sheet, write.cell, cacheText(write), {
			formula: 'Inh',
			...(inchTagged(write) ? { unit: 'IN' } : {}),
		});
	}
}

/** Prove a stencil connector of either kind: Visio's Dynamic connector, or a straight line master. */
export function proveAnyStencilConnector(shape: Element): void {
	if (isFormulaLine(shape)) proveStencilLine(shape);
	else proveStencilConnector(shape);
}
