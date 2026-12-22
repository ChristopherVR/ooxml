// Keeps shapes in place when their parent and their position come from different people. A position
// counts from the origin of the group a shape is in, so its entry names that group (`p`, written by
// write-shapes.ts). Where the shape has ended up in another one (two people grouped, ungrouped or
// moved it at once, or one undid a grouping after the other moved a member), the entry is
// expressed anew for the group the shape is in now, so the shape stays where its author put it on
// the page. The ends of a connector are positions too, so it stays on the shapes it is glued to.
// Without `p` (seeded, or written by a peer on an earlier release) the position is taken as it is.
import { composeMatrix } from '../edit-connector-world';
import { transform } from '../geometry';
import type { VisioMatrix } from '../model';
import type { RoomMemory } from './memory';
import { attrOf } from './scan';
import {
	type CellEntry,
	type ShapeEntry,
	type SharedDrawing,
	cellEntry,
	setIfChanged,
	shapeEntry,
} from './schema';

/** How the inside of a shape lies on the page. */
interface Frame {
	matrix: VisioMatrix;
	angle: number;
	flipX: boolean;
	flipY: boolean;
}
const PAGE: Frame = { matrix: [1, 0, 0, 1, 0, 0], angle: 0, flipX: false, flipY: false };
const POINTS = [
	['PinX', 'PinY'],
	['BeginX', 'BeginY'],
	['EndX', 'EndY'],
] as const;
const MAX_DEPTH = 100;
/** The largest coordinate or size that a repair reads or writes. */
export const LIMIT = 1e6;

/** The cells whose value depends on the group a shape is in, as piece paths. */
export const FRAME_CELLS: ReadonlySet<string> = new Set(
	[...POINTS.flat(), 'Angle', 'FlipX', 'FlipY'].map((name) => `c/${name}`),
);

const invert = ([a, b, c, d, e, f]: VisioMatrix): VisioMatrix | undefined => {
	const det = a * d - b * c;
	if (!Number.isFinite(det) || Math.abs(det) < 1e-12) return undefined;
	return [d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det];
};
const tidy = (value: number): number => Number(value.toFixed(12)) + 0;
const turned = (angle: number): number => {
	const turn = Math.atan2(Math.sin(angle), Math.cos(angle));
	return Math.abs(Math.abs(turn) - Math.PI) < 1e-12 ? Math.PI : turn;
};

/** The number a cell entry holds, within what a drawing can. */
export function numberIn(entry: CellEntry | undefined): number | undefined {
	const text = entry?.xml && attrOf(entry.xml.slice(0, entry.xml.indexOf('>') + 1), 'V');
	const value = text ? Number(text) : Number.NaN;
	return Number.isFinite(value) && Math.abs(value) <= LIMIT ? value : undefined;
}

/** Puts a shape in another group (none: on the page); `repairFrames` then expresses its position. */
export function setParent(shared: SharedDrawing, full: string, parent: string | undefined): void {
	const { parent: from, ...entry } = shapeEntry(shared.shapes.get(full))!;
	shared.shapes.set(full, parent === undefined ? entry : { ...entry, parent });
	for (const path of FRAME_CELLS) {
		const key = `${full}/${path}`;
		const cell = cellEntry(shared.cells.get(key));
		if (cell && cell.p === undefined) shared.cells.set(key, { ...cell, p: from ?? '' });
	}
}

/** Writes `value` in a Cell element. A shape's own formula cannot give the new value; a line's does. */
export function withValue(xml: string, value: number, keepFormula: boolean): string {
	const end = xml.indexOf('>') + 1;
	let tag = xml.slice(0, end);
	if (!keepFormula) tag = tag.replace(/\sF\s*=\s*(?:"[^"]*"|'[^']*')/, '');
	return tag.replace(/(\sV\s*=\s*)(?:"[^"]*"|'[^']*')/, `$1"${value}"`) + xml.slice(end);
}

/** Expresses every position anew that was written in another group than its shape is in. */
export function repairFrames(
	shared: SharedDrawing,
	memory: RoomMemory,
	shapes: ReadonlyMap<string, ShapeEntry>,
): void {
	const cell = (full: string, name: string): CellEntry | undefined =>
		cellEntry(shared.cells.get(`${full}/c/${name}`));
	/** The frame of a group, also one that is gone: its members were placed in it. */
	const frameOf = (scope: string, key: string, depth = 0): Frame | undefined => {
		if (key === '') return PAGE;
		if (depth > MAX_DEPTH) return undefined;
		const full = `${scope}/${key}`;
		const here = shapeEntry(shared.shapes.get(full));
		const entry = here ?? shapeEntry(memory.at('shapes', full)?.value);
		if (!entry) return undefined;
		const read = (name: string): number | undefined =>
			numberIn(
				cell(full, name) ??
					(here ? undefined : cellEntry(memory.at('cells', `${full}/c/${name}`)?.value)),
			);
		const [x, y, width, height] = [read('PinX'), read('PinY'), read('Width'), read('Height')];
		// An instance takes what it lacks from its master, which is not read here.
		const inherits = /\sMaster(?:Shape)?\s*=/.test(entry.open);
		const localX = read('LocPinX') ?? (inherits || width === undefined ? undefined : width / 2);
		const localY = read('LocPinY') ?? (inherits || height === undefined ? undefined : height / 2);
		if (x === undefined || y === undefined || localX === undefined || localY === undefined)
			return undefined;
		const parent = frameOf(scope, entry.parent ?? '', depth + 1);
		if (!parent) return undefined;
		const angle = read('Angle') ?? 0;
		const flipX = (read('FlipX') ?? 0) !== 0;
		const flipY = (read('FlipY') ?? 0) !== 0;
		return {
			matrix: composeMatrix(parent.matrix, transform(x, y, localX, localY, angle, flipX, flipY)),
			angle: parent.angle + (parent.flipX !== parent.flipY ? -angle : angle),
			flipX: parent.flipX !== flipX,
			flipY: parent.flipY !== flipY,
		};
	};

	const depthOf = (full: string): number => {
		const scope = full.slice(0, full.indexOf('/'));
		let depth = 0;
		for (let up = shapes.get(full)?.parent; up !== undefined && depth <= MAX_DEPTH; depth++)
			up = shapes.get(`${scope}/${up}`)?.parent;
		return depth;
	};
	const strayed = new Set<string>();
	for (const [key, value] of shared.cells) {
		const slash = key.indexOf('/', key.indexOf('/') + 1);
		if (slash < 0 || !FRAME_CELLS.has(key.slice(slash + 1))) continue;
		const written = cellEntry(value)?.p;
		const shape = written === undefined ? undefined : shapes.get(key.slice(0, slash));
		if (shape && written !== (shape.parent ?? '')) strayed.add(key.slice(0, slash));
	}
	// Outer shapes first: where a group lies decides what its members' positions become.
	const order = [...strayed].map((full) => [depthOf(full), full] as const);
	for (const [, full] of order.sort((a, b) => a[0] - b[0] || (a[1] < b[1] ? -1 : 1))) {
		const scope = full.slice(0, full.indexOf('/'));
		const now = shapes.get(full)!.parent ?? '';
		const target = frameOf(scope, now);
		const back = target && invert(target.matrix);
		if (!target || !back) continue;
		const line = shared.cells.has(`${full}/c/BeginX`);
		const put = (name: string, value: number): void => {
			const entry = cell(full, name)!;
			const own = numberIn(entry);
			if (own !== undefined)
				setIfChanged(shared.cells, `${full}/c/${name}`, {
					...entry,
					xml: withValue(entry.xml!, tidy(value), line),
					p: now,
					w: entry.w ?? [entry.p ?? now, own],
				});
		};
		for (const names of POINTS) {
			const entries = names.map((name) => cell(full, name));
			const values = entries.map(numberIn);
			if (values.includes(undefined) || entries.every((e) => (e!.p ?? now) === now)) continue;
			// Each coordinate is one equation for the point in the group the shape is in now: the two
			// can come from different people, who saw the shape in different groups.
			const rows = entries.map((entry, axis) => {
				const frame = frameOf(scope, entry!.p ?? now);
				const inverse = frame && invert(frame.matrix);
				const m = inverse && composeMatrix(inverse, target.matrix);
				return m && ([m[axis]!, m[axis + 2]!, values[axis]! - m[axis + 4]!] as const);
			});
			const [first, second] = rows;
			if (!first || !second) continue;
			const det = first[0] * second[1] - first[1] * second[0];
			if (Math.abs(det) < 1e-9) continue;
			const x = (first[2] * second[1] - first[1] * second[2]) / det;
			const y = (first[0] * second[2] - first[2] * second[0]) / det;
			// Both or none: half a point would be worked out again, from its rounded half, for ever.
			if (Math.abs(x) > LIMIT || Math.abs(y) > LIMIT) continue;
			put(names[0], x);
			put(names[1], y);
		}
		for (const name of ['Angle', 'FlipX', 'FlipY'] as const) {
			const entry = cell(full, name);
			const value = numberIn(entry);
			if (value === undefined || (entry!.p ?? now) === now) continue;
			const from = frameOf(scope, entry!.p!);
			if (!from) continue;
			if (name === 'Angle') {
				const page = from.angle + (from.flipX !== from.flipY ? -value : value);
				const own = page - target.angle;
				// A line's angle follows its ends.
				if (!line) put(name, turned(target.flipX !== target.flipY ? -own : own));
			} else {
				const flip = name === 'FlipX' ? 'flipX' : 'flipY';
				if (!line) put(name, (value !== 0) !== (from[flip] !== target[flip]) ? 1 : 0);
			}
		}
	}
}
