// Keeps drawn connectors whole when several people changed them at once. The ends of one can come
// from one person and its length, angle and path from another, so those are worked out anew from
// the ends (their glue: repair-glue.ts).
import { LINE_DERIVED, derivedLineValue, plainRoute } from '../line-derived';
import type { RoomMemory } from './memory';
import { VISIO_ROUTE_STUB } from '../connector-route';
import { pageShapes, settleShapes } from './repair';
import { formulaIn, repairGlue } from './repair-glue';
import { LIMIT, numberIn, repairFrames, withValue } from './repair-frames';
import { attrOf } from './scan';
import {
	type CellEntry,
	type ShapeEntry,
	type SharedDrawing,
	cellEntry,
	setIfChanged,
} from './schema';

const same = (a: number | undefined, b: number): boolean =>
	a !== undefined && Math.abs(a - b) <= 1e-12 * Math.max(1, Math.abs(a), Math.abs(b));

/** The cells of a connector drawn here that depend on its route: [name, value, formula]. */
function routedCells(straight: boolean, dx: number, dy: number): [string, number, string][] {
	return straight
		? [
				['Width', Math.hypot(dx, dy), 'SQRT((EndX-BeginX)^2+(EndY-BeginY)^2)'],
				['Height', 0, ''],
				['Angle', Math.atan2(dy, dx), 'ATAN2(EndY-BeginY,EndX-BeginX)'],
				['LocPinX', Math.hypot(dx, dy) / 2, 'Width*0.5'],
				['LocPinY', 0, 'Height*0.5'],
			]
		: [
				['Width', dx, 'EndX-BeginX'],
				['Height', dy, 'EndY-BeginY'],
				['Angle', 0, ''],
				['LocPinX', dx / 2, 'Width*0.5'],
				['LocPinY', dy / 2, 'Height*0.5'],
			];
}

type Point = readonly [x: number, y: number];
type Values = [name: string, value: number | string, formula: string][];
const near = (a: number, b: number): boolean => Math.abs(a - b) < 1e-9;

/** The rows of a path along `route`, as the editor writes them. The first is the MoveTo. */
function drawnPath(route: 'straight' | 'curved' | 'bent', dx: number, dy: number): Values[] {
	const point = ([x, y]: Point): Values => [
		['X', x, ''],
		['Y', y, ''],
	];
	if (route === 'straight')
		return [
			[
				['X', 0, 'Width*0'],
				['Y', 0, ''],
			],
			[
				['X', Math.hypot(dx, dy), 'Width*1'],
				['Y', 0, ''],
			],
		];
	if (route === 'bent') return [point([0, 0]), ...plainRoute(dx, dy).map(point)];
	const curve = `NURBS(1,3,1,1,${dx / 2},0,0,1,${dx / 2},${dy},0,1)`;
	const knots: Values = [
		['A', 0, ''],
		['B', 1, ''],
		['C', 0, ''],
		['D', 1, ''],
		['E', curve, curve],
	];
	return [point([0, 0]), [...point([dx, dy]), ...knots]];
}

/** Whether the control points in `xml` are those of a curve to (`dx`, `dy`), not of an earlier one. */
function curveFits(xml: string, dx: number, dy: number): boolean {
	const numbers = /^NURBS\(([^)]*)\)$/i
		.exec(attrOf(xml, 'V') ?? '')?.[1]
		?.split(',')
		.map(Number);
	const [ax, ay, bx, by] = [4, 5, 8, 9].map((i) => numbers?.[i] ?? Number.NaN) as [
		number,
		number,
		number,
		number,
	];
	const close = (a: number, b: number) => Math.abs(a - b) < 1e-6;
	if (close(ax, dx / 2) && close(ay, 0) && close(bx, dx / 2) && close(by, dy)) return true;
	// The editor's handles leave either end as far as `visioCurvedRoute` reaches.
	const reach = Math.max(Math.hypot(dx, dy) * 0.4, VISIO_ROUTE_STUB);
	return close(Math.hypot(ax, ay), reach) && close(Math.hypot(bx - dx, by - dy), reach);
}

/**
 * Whether a path turns at right angles only. On the page it also follows the axes; the route of a
 * connector in a group follows those of the page, so in a turned group it lies at an angle.
 */
function squareTurns(points: readonly Point[], grouped: boolean): boolean {
	let first: Point | undefined = grouped ? undefined : [1, 0];
	return points.slice(1).every(([x, y], i) => {
		const [dx, dy] = [x - points[i]![0], y - points[i]![1]];
		const length = Math.hypot(dx, dy);
		if (length < 1e-9) return true;
		const [ux, uy] = [dx / length, dy / length];
		first ??= [ux, uy];
		const [cos, sin] = [ux * first[0] + uy * first[1], ux * first[1] - uy * first[0]];
		return Math.min(Math.abs(cos), Math.abs(sin)) < 1e-6;
	});
}

interface Row {
	path: string;
	entry: CellEntry;
}
interface Line {
	/** Someone in this room wrote an end or a part of the path. */
	changed: boolean;
	sections: Set<string>;
	rows: Row[];
	/** Every entry in a row, also one whose row is gone. */
	keys: string[];
}
// The angle and the pin too: they can be all that is left of an edit when an earlier release's
// entries, which carry no `p`, win on the ends.
const PLACED = /^(?:c\/(?:(?:Begin|End|Pin)[XY]|Angle)$|s\/Geometry)/;
const GEOMETRY = /^(s\/Geometry[^/]*)(\/r\/[^/]+)?/;

/** The lines drawn here, with their paths. */
function drawnLines(
	shared: SharedDrawing,
	shapes: ReadonlyMap<string, ShapeEntry>,
): Map<string, Line> {
	const lines = new Map<string, Line>();
	for (const [full, { open }] of shapes)
		if (shared.cells.has(`${full}/c/BeginX`) && !/\sMaster(?:Shape)?\s*=/.test(open))
			lines.set(full, { changed: false, sections: new Set(), rows: [], keys: [] });
	if (!lines.size) return lines;
	for (const [key, value] of shared.cells) {
		const slash = key.indexOf('/', key.indexOf('/') + 1);
		const line = lines.get(key.slice(0, slash));
		const entry = line && cellEntry(value);
		if (!line || !entry) continue;
		const path = key.slice(slash + 1);
		if (entry.p !== undefined && PLACED.test(path)) line.changed = true;
		const [whole, section, row] = GEOMETRY.exec(path) ?? [];
		if (section === undefined) continue;
		line.sections.add(section);
		if (row === undefined) continue;
		line.keys.push(key);
		if (whole === path) line.rows.push({ path: key, entry });
	}
	return lines;
}

/** Works out the cells and the path of each drawn line that do not follow from its ends. */
function repairLines(shared: SharedDrawing, shapes: ReadonlyMap<string, ShapeEntry>): void {
	const value = (key: string): number | undefined => numberIn(cellEntry(shared.cells.get(key)));
	const formula = (key: string): string =>
		formulaIn(cellEntry(shared.cells.get(key))).toLowerCase();
	const put = (key: string, next: number): void => {
		const now = value(key);
		if (now === undefined || same(now, next)) return;
		const entry = cellEntry(shared.cells.get(key))!;
		shared.cells.set(key, { ...entry, xml: withValue(entry.xml!, next, true) });
	};
	/** Writes an entry anew; what it says of its group stays. */
	const write = (key: string, entry: CellEntry): void => {
		const { p, w } = cellEntry(shared.cells.get(key)) ?? {};
		setIfChanged(shared.cells, key, {
			...entry,
			...(p === undefined ? {} : { p }),
			...(w ? { w } : {}),
		});
	};
	const cell = (key: string, pos: number, [name, v, f]: Values[number]): void =>
		write(key, {
			pos,
			// Without its unit Visio cannot read the formula of a curve (`edit-connector-layout.ts`).
			xml: `<Cell N="${name}" V="${v}"${name === 'E' ? ' U="NURBS"' : ''}${f && ` F="${f}"`}/>`,
		});
	for (const [full, { changed, sections, rows, keys }] of drawnLines(shared, shapes)) {
		// What a file brought stays as it is.
		if (!changed) continue;
		const at = (name: string) => value(`${full}/c/${name}`);
		const [bx, by, ex, ey] = ['BeginX', 'BeginY', 'EndX', 'EndY'].map(at);
		if (bx === undefined || by === undefined || ex === undefined || ey === undefined) continue;
		const [dx, dy] = [ex - bx, ey - by];
		// Longer than what can be read again: it would be written with every repair.
		if (Math.hypot(dx, dy) > LIMIT) continue;
		for (const name of LINE_DERIVED) {
			const key = `${full}/c/${name}`;
			const next = derivedLineValue(formula(key), { bx, by, ex, ey }, (size) => at(size) ?? 0);
			// Half a turn either way is the same angle.
			const half =
				name === 'Angle' && [at(name), next].every((v) => same(v && Math.abs(v), Math.PI));
			if (next !== undefined && !half) put(key, next);
		}
		rows.sort((a, b) => a.entry.pos - b.entry.pos || (a.path < b.path ? -1 : 1));
		const types = rows.map(({ entry }) => attrOf(entry.open ?? '', 'T'));
		const moves = types[0] === 'MoveTo';
		const path = rows.slice(moves ? 1 : 0).map((row) => row.path);
		for (const row of path)
			if (formula(`${row}/c/X`) === 'width*1') put(`${row}/c/X`, at('Width') ?? 0);
		const width = formula(`${full}/c/Width`);
		if (at('ObjType') !== 2 || !/^(?:sqrt\(|endx-beginx$)/.test(width)) continue;
		// Any other path is one that neither the editor nor its route drew.
		const drawn = types.slice(moves ? 1 : 0);
		if (sections.size !== 1 || !rows.length) continue;
		if (!drawn.every((type) => type === 'LineTo' || type === 'NURBSTo')) continue;
		// A connector drawn here: its route decides the form of its cells and path.
		const curved = at('ConLineRouteExt') === 2;
		const style = at('ShapeRouteStyle');
		const straight =
			!curved && (style === 16 || (style === undefined && at('ConLineRouteExt') === undefined));
		const pointOf = (row: string): Point => [value(`${row}/c/X`) ?? 0, value(`${row}/c/Y`) ?? 0];
		const points = [moves ? pointOf(rows[0]!.path) : ([0, 0] as const), ...path.map(pointOf)];
		const [x, y] = points.at(-1)!;
		const cells = routedCells(straight, dx, dy);
		const curve = cellEntry(shared.cells.get(`${path[0]}/c/E`))?.xml ?? '';
		if (
			moves &&
			points[0]!.every((v) => near(v, 0)) &&
			cells.every(([name, , source]) => formula(`${full}/c/${name}`) === source.toLowerCase()) &&
			near(x, straight ? Math.hypot(dx, dy) : dx) &&
			near(y, straight ? 0 : dy) &&
			drawn.every((type) => type === (curved ? 'NURBSTo' : 'LineTo')) &&
			(straight || curved
				? path.length === 1 && (!curved || curveFits(curve, dx, dy))
				: squareTurns(points, shapes.get(full)?.parent !== undefined))
		)
			continue;
		for (const values of cells) {
			const key = `${full}/c/${values[0]}`;
			cell(key, cellEntry(shared.cells.get(key))?.pos ?? 0, values);
		}
		const section = `${full}/${[...sections][0]}/r/`;
		const first = rows[0]!.entry.pos;
		const kept = new Set<string>();
		const route = straight ? 'straight' : curved ? 'curved' : 'bent';
		for (const [i, values] of drawnPath(route, dx, dy).entries()) {
			const row = `${section}${i + 1}`;
			const type = i === 0 ? 'MoveTo' : curved ? 'NURBSTo' : 'LineTo';
			write(row, { pos: first + i, open: `<Row IX="${i + 1}" T="${type}">` });
			kept.add(row);
			for (const [n, item] of values.entries()) {
				cell(`${row}/c/${item[0]}`, n, item);
				kept.add(`${row}/c/${item[0]}`);
			}
		}
		for (const key of keys) if (!kept.has(key)) shared.cells.delete(key);
	}
}

/** Mends the glue, the group, the cells and the path of connectors. Run it in a transaction. */
export function repairConnectors(shared: SharedDrawing, memory: RoomMemory): void {
	const shapes = pageShapes(shared);
	repairGlue(shared, memory, shapes);
	repairFrames(shared, memory, shapes);
	repairLines(shared, shapes);
	// A group that only held connectors is empty now.
	settleShapes(shared, memory);
	const left = pageShapes(shared);
	// Another connector may have been glued to a group that went just now.
	if ([...shapes.keys()].some((key) => !left.has(key))) repairGlue(shared, memory, left);
}
