// Keeps drawn connectors whole when several people changed them at once. The ends of one can come
// from one person and its length, angle and path from another, so those are worked out anew from
// the ends. A connector whose shapes are no longer all beside it in its group goes to the page: the
// editors take a connector in a group only between two members, and else refuse to move the group.
import { LINE_DERIVED, derivedLineValue, plainRoute } from '../line-derived';
import type { RoomMemory } from './memory';
import { pageShapes } from './repair';
import { numberIn, repairFrames, setParent, withValue } from './repair-frames';
import { attrOf } from './scan';
import {
	type CellEntry,
	type ConnectEntry,
	type ShapeEntry,
	type SharedDrawing,
	cellEntry,
	connectEntry,
	shapeEntry,
} from './schema';

const same = (a: number | undefined, b: number): boolean =>
	a !== undefined && Math.abs(a - b) <= 1e-12 * Math.max(1, Math.abs(a), Math.abs(b));

interface Glue {
	/** Key of the Connect entry. */
	key: string;
	entry: ConnectEntry;
	target: string;
}
const formulaIn = (entry: CellEntry | undefined): string =>
	attrOf(entry?.xml ?? '', 'F')?.replace(/\s+/g, '') ?? '';
/** The key of the one shape a cell's formula names, as its author meant it. */
const named = (entry: CellEntry | undefined): string | undefined => entry?.r?.[1];

/**
 * Mends the glue of connectors that several people changed: an end is glued when its Connect
 * entry, its two formulas and its trigger all say the same shape, and is let go otherwise. Then
 * takes connectors out of groups that the shapes they are glued to are not in (any more).
 */
function repairGlue(
	shared: SharedDrawing,
	memory: RoomMemory,
	shapes: Map<string, ShapeEntry>,
): void {
	const glued = new Map<string, Glue[]>();
	const seen = new Set<string>();
	for (const key of [...shared.connects.keys()].sort()) {
		const entry = connectEntry(shared.connects.get(key));
		// An end without a key is one that the file does not name either.
		if (!entry?.fk || !entry.tk) continue;
		const scope = key.slice(0, key.indexOf('/') + 1);
		const full = scope + entry.fk;
		// The key holds the ids as well: after a renumbering an undo can bring back the same glue.
		const same = [full, entry.fc, entry.tk, entry.tc].join('\n');
		if (seen.has(same)) {
			shared.connects.delete(key);
			continue;
		}
		seen.add(same);
		const list = glued.get(full) ?? [];
		list.push({ key, entry, target: scope + entry.tk });
		glued.set(full, list);
	}
	const cell = (full: string, name: string) => cellEntry(shared.cells.get(`${full}/c/${name}`));
	for (const [full, { parent, open }] of shapes) {
		if (!cell(full, 'BeginX') || /\sMasterShape\s*=/.test(open)) continue;
		const edited = ['BeginX', 'EndX'].some((name) => cell(full, name)?.p !== undefined);
		const targets: string[] = [];
		for (const end of ['Begin', 'End']) {
			const rows = (glued.get(full) ?? []).filter((row) => row.entry.fc === `${end}X`);
			const ends = [`${end}X`, `${end}Y`];
			// A file can hold glue of any kind: only what happened in this room is mended, which is an
			// end that someone wrote or whose shape is gone.
			if (
				!ends.some((name) => cell(full, name)?.p !== undefined) &&
				rows.every((row) => shapes.has(row.target))
			) {
				targets.push(...rows.map((row) => row.target));
				continue;
			}
			const trigger = `${end.slice(0, 3)}Trigger`;
			const holds = ({ entry, target }: Glue): boolean =>
				shapes.has(target) &&
				[trigger, ...ends].every((name) => {
					const other = cell(full, name);
					const source = formulaIn(other);
					if (name === trigger && !other) return true;
					if ((named(other) ?? entry.tk) !== entry.tk) return false;
					if (name === trigger) return /^_XFTRIGGER\(Sheet/i.test(source);
					return entry.tc.startsWith('Pin')
						? /^_WALKGLUE\(/i.test(source)
						: /^PAR\(PNT\(/i.test(source) && source.includes(`!${entry.tc},`);
				});
			const kept = rows.find(holds);
			if (kept) targets.push(kept.target);
			for (const row of rows) if (row !== kept) shared.connects.delete(row.key);
			if (kept) continue;
			for (const name of /\sMaster\s*=/.test(open) ? ends : [...ends, trigger]) {
				const entry = cell(full, name);
				if (!/^(?:_WALKGLUE|PAR\(PNT|_XFTRIGGER)\(/i.test(formulaIn(entry))) continue;
				const { r: _named, ...rest } = entry!;
				const value = name === trigger ? 0 : numberIn(entry);
				if (value === undefined) continue;
				shared.cells.set(`${full}/c/${name}`, { ...rest, xml: withValue(rest.xml!, value, false) });
			}
		}
		if (parent === undefined) continue;
		// A plain line may be in any group.
		if (!targets.length && numberIn(cell(full, 'ObjType')) !== 2 && !cell(full, 'BegTrigger'))
			continue;
		if (targets.filter((target) => shapes.get(target)?.parent === parent).length > 1) continue;
		const former = memory.members.get(full.slice(0, full.indexOf('/') + 1) + parent);
		if (!edited && !targets.some((target) => former?.has(target))) continue;
		setParent(shared, full, undefined);
		shapes.set(full, shapeEntry(shared.shapes.get(full))!);
	}
}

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

/** Works out the cells and the path of each drawn line that do not follow from its ends. */
function repairLines(shared: SharedDrawing, shapes: ReadonlyMap<string, ShapeEntry>): void {
	const rows = new Map<string, { path: string; pos: number }[]>();
	for (const [full, { open }] of shapes)
		if (shared.cells.has(`${full}/c/BeginX`) && !/\sMaster(?:Shape)?\s*=/.test(open))
			rows.set(full, []);
	if (!rows.size) return;
	for (const [key, value] of shared.cells) {
		const at = key.indexOf('/s/Geometry');
		if (at < 0 || !/\/r\/[^/]+$/.test(key)) continue;
		rows.get(key.slice(0, at))?.push({ path: key, pos: cellEntry(value)?.pos ?? 0 });
	}
	const value = (key: string): number | undefined => numberIn(cellEntry(shared.cells.get(key)));
	const formula = (key: string): string =>
		formulaIn(cellEntry(shared.cells.get(key))).toLowerCase();
	const put = (key: string, next: number): void => {
		const now = value(key);
		if (now === undefined || same(now, next)) return;
		const entry = cellEntry(shared.cells.get(key))!;
		shared.cells.set(key, { ...entry, xml: withValue(entry.xml!, next, true) });
	};
	for (const [full, list] of rows) {
		const at = (name: string) => value(`${full}/c/${name}`);
		const [bx, by, ex, ey] = ['BeginX', 'BeginY', 'EndX', 'EndY'].map(at);
		if (bx === undefined || by === undefined || ex === undefined || ey === undefined) continue;
		for (const name of LINE_DERIVED) {
			const key = `${full}/c/${name}`;
			const next = derivedLineValue(formula(key), { bx, by, ex, ey }, (size) => at(size) ?? 0);
			// Half a turn either way is the same angle.
			const half =
				name === 'Angle' && [at(name), next].every((v) => same(v && Math.abs(v), Math.PI));
			if (next !== undefined && !half) put(key, next);
		}
		list.sort((a, b) => a.pos - b.pos || (a.path < b.path ? -1 : 1));
		const path = list.slice(1).map((row) => row.path);
		for (const row of path)
			if (formula(`${row}/c/X`) === 'width*1') put(`${row}/c/X`, at('Width') ?? 0);
		const width = formula(`${full}/c/Width`);
		if (at('ObjType') !== 2 || !path.length || !/^(?:sqrt\(|endx-beginx$)/.test(width)) continue;
		// A connector drawn here: its route decides the form of its cells and path.
		const [dx, dy] = [ex - bx, ey - by];
		const curved = at('ConLineRouteExt') === 2;
		const style = at('ShapeRouteStyle');
		const straight =
			!curved && (style === 16 || (style === undefined && at('ConLineRouteExt') === undefined));
		const points = path.map((row) => [value(`${row}/c/X`) ?? 0, value(`${row}/c/Y`) ?? 0] as const);
		const near = (a: number, b: number) => Math.abs(a - b) < 1e-9;
		const [x, y] = points.at(-1)!;
		const cells = routedCells(straight, dx, dy);
		if (
			cells.every(([name, , source]) => formula(`${full}/c/${name}`) === source.toLowerCase()) &&
			near(x, straight ? Math.hypot(dx, dy) : dx) &&
			near(y, straight ? 0 : dy) &&
			(straight || curved
				? path.length === 1 && shared.cells.has(`${path[0]}/c/E`) === curved
				: points.every(
						([x, y], i) => near(x, points[i - 1]?.[0] ?? 0) || near(y, points[i - 1]?.[1] ?? 0),
					))
		)
			continue;
		const cell = (key: string, pos: number, name: string, v: number | string, f: string): void => {
			const { p, w } = cellEntry(shared.cells.get(key)) ?? {};
			shared.cells.set(key, {
				pos,
				xml: `<Cell N="${name}" V="${v}"${f && ` F="${f}"`}/>`,
				...(p === undefined ? {} : { p }),
				...(w ? { w } : {}),
			});
		};
		for (const [name, v, f] of cells) {
			const key = `${full}/c/${name}`;
			cell(key, cellEntry(shared.cells.get(key))?.pos ?? 0, name, v, f);
		}
		for (const row of path)
			for (const key of [...shared.cells.keys()])
				if (key === row || key.startsWith(`${row}/`)) shared.cells.delete(key);
		const nurbs = `NURBS(1,3,1,1,${dx / 2},0,0,1,${dx / 2},${dy},0,1)`;
		const drawn: [string, number | string, string][][] = straight
			? [
					[
						['X', Math.hypot(dx, dy), 'Width*1'],
						['Y', 0, ''],
					],
				]
			: curved
				? [
						[
							...Object.entries({ X: dx, Y: dy, A: 0, B: 1, C: 0, D: 1 }).map(
								([name, v]): [string, number, string] => [name, v, ''],
							),
							['E', nurbs, nurbs],
						],
					]
				: plainRoute(dx, dy).map(([x, y]) => [
						['X', x, ''],
						['Y', y, ''],
					]);
		const section = list[0]!.path.replace(/[^/]+$/, '');
		for (const [i, values] of drawn.entries()) {
			const row = `${section}${i + 2}`;
			const open = `<Row IX="${i + 2}" T="${curved ? 'NURBSTo' : 'LineTo'}">`;
			shared.cells.set(row, { pos: list[0]!.pos + i + 1, open });
			for (const [n, [name, v, f]] of values.entries()) cell(`${row}/c/${name}`, n, name, v, f);
		}
	}
}

/** Mends the glue, the group, the cells and the path of connectors. Run it in a transaction. */
export function repairConnectors(shared: SharedDrawing, memory: RoomMemory): void {
	const shapes = pageShapes(shared);
	repairGlue(shared, memory, shapes);
	repairFrames(shared, memory, shapes);
	repairLines(shared, shapes);
}
