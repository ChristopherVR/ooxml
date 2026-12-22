// Mends the glue of connectors that several people changed at once. A connector whose shapes are no
// longer all beside it in its group goes to the page: the editors take a connector in a group only
// between two members, and else refuse to move the group.
import type { RoomMemory } from './memory';
import { numberIn, setParent, withValue } from './repair-frames';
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

interface Glue {
	/** Key of the Connect entry. */
	key: string;
	entry: ConnectEntry;
	target: string;
}
export const formulaIn = (entry: CellEntry | undefined): string =>
	attrOf(entry?.xml ?? '', 'F')?.replace(/\s+/g, '') ?? '';
/** The key of the one shape a cell's formula names, as its author meant it. */
const named = (entry: CellEntry | undefined): string | undefined => entry?.r?.[1];

/**
 * Mends the glue of connectors that several people changed: an end is glued when its Connect
 * entry, its two formulas and its trigger all say the same shape, and is let go otherwise. Then
 * takes connectors out of groups that the shapes they are glued to are not in (any more).
 */
export function repairGlue(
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
		const group = full.slice(0, full.indexOf('/') + 1) + parent;
		const former = memory.members.get(group);
		if (!edited && !targets.some((target) => former?.has(target))) continue;
		setParent(shared, full, undefined);
		// Nobody else may be left in the group.
		memory.members.set(group, (former ?? new Set()).add(full));
		shapes.set(full, shapeEntry(shared.shapes.get(full))!);
	}
}
