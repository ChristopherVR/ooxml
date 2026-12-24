// Changes of one saved version to content that the other version moved. The merge goes by address, so
// a value, format, note, size or reference for a row that is elsewhere now would land at another item.
import { snapshotEqual } from '../../collab/merge-values';
import { parseAddress } from '../address';
import type { Worksheet } from '../model';
import { parseRowKey, parseSpanKey } from './lines';
import { parseKey, type VersionEntries } from './merge-entries';
import { type LineValue, movedSpan, replacedLines, type Span } from './merge-lines';
import { differences, placesIn, references, type Touch } from './merge-places';
import { isRecord } from './schema';

type Lines = Map<number, unknown>;
type Versions = readonly [VersionEntries, VersionEntries, VersionEntries];
interface SheetVersion {
	name: string;
	sheet: Worksheet;
	/** What each address has: its cell and its note. */
	cells: Map<string, unknown>;
	notes: Map<string, unknown>;
	rows: Lines;
	cols: Lines;
}
interface LineMoves {
	span: Span | undefined;
	/** Lines whose item was removed or replaced where it was. */
	replaced: ReadonlySet<number>;
}
type SheetMoves = Record<'rows' | 'cols', LineMoves>;

/** Sheet properties compared cell by cell, or that name no place of an item. */
const NOT_PLACES = new Set([
	'name',
	'codeName',
	'sheetId',
	'state',
	'partName',
	'rows',
	'rowInfo',
	'columns',
	'comments',
	'threadedCommentsXml',
	'view',
	'windowViews',
]);

/** What a cell holds without its format, or the text of a note, to look for it elsewhere. */
export function contentOf(entry: unknown): string | undefined {
	if (!isRecord(entry)) return undefined;
	if (typeof entry.f === 'string') return `=${entry.f}`;
	const value = entry.v ?? entry.text;
	return value === undefined || value === null || value === ''
		? undefined
		: `${typeof value} ${String(value)}`;
}

function readSheets({ sheets, entries }: VersionEntries): Map<string, SheetVersion> {
	const out = new Map<string, SheetVersion>();
	for (const [id, { sheet }] of sheets)
		out.set(id, {
			name: sheet.name,
			sheet,
			cells: new Map(),
			notes: new Map(),
			rows: new Map(),
			cols: new Map(),
		});
	for (const [key, entry] of entries) {
		const { id, kind, name } = parseKey(key);
		const own = out.get(id);
		if (!own) continue;
		if (kind === 'cells' || kind === 'notes') own[kind].set(name, entry);
		else if (kind === 'rows') own.rows.set(parseRowKey(name) ?? -1, entry);
		else if (kind === 'cols') {
			const [min, max] = parseSpanKey(name) ?? [0, -1];
			for (let col = min; col <= max; col++) own.cols.set(col, entry);
		}
	}
	return out;
}

const union = <K>(...maps: ReadonlyMap<K, unknown>[]) =>
	new Set(maps.flatMap((m) => [...m.keys()]));

/** The rows and columns of a sheet that `own` moved. */
function movesOf(base: SheetVersion, own: SheetVersion): SheetMoves {
	const found: Record<'rows' | 'cols', LineValue[]> = { rows: [], cols: [] };
	const add = (
		row: number,
		col: number,
		kind: LineValue['kind'],
		before: string | undefined,
		after: string | undefined,
	) => {
		if (before === undefined && after === undefined) return;
		found.rows.push({ line: row, at: col, kind, before, after });
		found.cols.push({ line: col, at: row, kind, before, after });
	};
	const styleOf = (entry: unknown) => {
		const style = isRecord(entry) ? entry.s : undefined;
		return typeof style === 'string' ? style : undefined;
	};
	const places = [...union(base.cells, own.cells, base.notes, own.notes)]
		.flatMap((key) => {
			const at = parseAddress(key);
			return at ? [{ key, ...at }] : [];
		})
		.sort((a, b) => a.row - b.row || a.col - b.col);
	for (const { key, row, col } of places) {
		const [old, now] = [base.cells.get(key), own.cells.get(key)];
		const [before, after] = [contentOf(old), contentOf(now)];
		add(row, col, 'cell', before, after);
		// The format of a cell that has another value now went with that value.
		if (before === after) add(row, col, 'style', styleOf(old), styleOf(now));
		add(row, col, 'note', contentOf(base.notes.get(key)), contentOf(own.notes.get(key)));
	}
	for (const axis of ['rows', 'cols'] as const) {
		const size = (entry: unknown) =>
			isRecord(entry) && entry.size !== undefined ? String(entry.size) : undefined;
		for (const line of union(base[axis], own[axis])) {
			const [before, after] = [size(base[axis].get(line)), size(own[axis].get(line))];
			found[axis].push({ line, at: -1, kind: 'size', before, after });
		}
	}
	const [rows, cols] = [movedSpan(found.rows, false), movedSpan(found.cols, true)];
	return {
		rows: { span: rows, replaced: replacedLines(found.rows, false, cols) },
		cols: { span: cols, replaced: replacedLines(found.cols, true, rows) },
	};
}

/** Whether a changed place is one that holds another item in the version with `moves`. */
function isHit(touch: Touch, axis: 'rows' | 'cols', moves: SheetMoves, own: SheetMoves): boolean {
	const at = touch[axis];
	if (!at) return false;
	const { span, replaced } = moves[axis];
	const [first, last] = at;
	if (!touch.isShared && first === last && replaced.has(first)) return true;
	if (!span || last < span[0] || first > span[1]) return false;
	// Where both versions moved the same lines, what they agree on is the same item. Otherwise it is
	// chance: one removed a value, the other moved a blank there.
	if (touch.isSame && snapshotEqual(span, own[axis].span)) return false;
	// A range around all of the moved lines still holds the same items.
	return first > span[0] || last < span[1];
}

/** Everything in the workbook that a version changed. */
function touches(
	versions: Versions,
	sheets: readonly Map<string, SheetVersion>[],
	ownIndex: 1 | 2,
): Touch[] {
	const out: Touch[] = [];
	const add = (places: readonly Touch[]) => places.forEach((place) => out.push(place));
	const [before, own, other] = [sheets[0]!, sheets[ownIndex]!, sheets[3 - ownIndex]!];
	const names = [...own.values()].map(({ name }) => name);
	for (const [key, now] of own) {
		const { name } = now;
		const [old, theirs] = [before.get(key), other.get(key)];
		const compare = <K>(
			kind: 'cells' | 'notes' | 'rows' | 'cols',
			found: (key: K, value: unknown, how: Pick<Touch, 'isShared' | 'isSame'>) => void,
		) => {
			const [a, b, c] = [old, now, theirs].map(
				(sheet) => (sheet?.[kind] ?? new Map()) as ReadonlyMap<K, unknown>,
			) as [ReadonlyMap<K, unknown>, ReadonlyMap<K, unknown>, ReadonlyMap<K, unknown>];
			for (const place of union(a, b)) {
				const [was, is, twin] = [a.get(place), b.get(place), c.get(place)];
				if (!snapshotEqual(was, is))
					found(place, is, {
						isShared: !snapshotEqual(was, twin),
						isSame: snapshotEqual(is, twin),
					});
			}
		};
		for (const kind of ['cells', 'notes'] as const)
			compare<string>(kind, (address, entry, how) => {
				const at = parseAddress(address);
				if (!at) return;
				out.push({ sheet: name, rows: [at.row, at.row], cols: [at.col, at.col], ...how });
				if (kind !== 'cells' || how.isSame || !isRecord(entry)) return;
				const was = old?.cells.get(address);
				for (const field of ['f', 'a'] as const) {
					const text = entry[field];
					if (typeof text === 'string' && !(isRecord(was) && was[field] === text))
						add(references(text, name, names));
				}
			});
		for (const kind of ['rows', 'cols'] as const)
			compare<number>(kind, (line, _entry, how) =>
				out.push({ sheet: name, [kind]: [line, line], ...how }),
			);
		for (const field of new Set(Object.keys({ ...old?.sheet, ...now.sheet }))) {
			if (NOT_PLACES.has(field)) continue;
			const [was, is, twin] = [old, now, theirs].map((version) =>
				version ? (version.sheet as unknown as Record<string, unknown>)[field] : undefined,
			);
			if (!snapshotEqual(is, twin)) add(placesIn(differences(was, is), name, names));
		}
	}
	const defined = (index: number) => versions[index]!.book.definedNames;
	if (!snapshotEqual(defined(ownIndex), defined(3 - ownIndex)))
		for (const item of differences(defined(0), defined(ownIndex)) as ReturnType<typeof defined>)
			add(references(item.formula, '', names));
	return out;
}

/** The rows or columns that hold other items in one version, where the other changed some. */
export interface MovedBlock {
	sheet: string;
	rows?: Span;
	cols?: Span;
}

const joined = (a: Span | undefined, b: Span): Span =>
	a ? [Math.min(a[0], b[0]), Math.max(a[1], b[1])] : b;
const wholeSpan = ({ span, replaced }: LineMoves): Span | undefined => {
	let whole = span;
	for (const line of replaced) whole = joined(whole, [line, line]);
	return whole;
};

export interface Moves {
	/** Where a merge by address would put a change at another item. */
	blocks: MovedBlock[];
	/** Every sheet in which a version moved something. */
	sheets: ReadonlySet<string>;
}

export function movedBlocks(versions: Versions): Moves {
	const sheets = versions.map(readSheets);
	const blocks = new Map<string, MovedBlock>();
	const moved = new Set<string>();
	const found = ([1, 2] as const).map((index) => {
		const moves = new Map<string, SheetMoves>();
		for (const [key, own] of sheets[index]!) {
			const base = sheets[0]!.get(key);
			if (base) moves.set(key, movesOf(base, own));
		}
		return moves;
	});
	for (const [index, moves] of found.entries()) {
		const isMoved = ({ span, replaced }: LineMoves) => !!span || replaced.size > 0;
		for (const [key, { rows, cols }] of moves) if (isMoved(rows) || isMoved(cols)) moved.add(key);
		if (![...moves.values()].some(({ rows, cols }) => isMoved(rows) || isMoved(cols))) continue;
		const other = index === 0 ? 2 : 1;
		const changes = new Map<string, Touch[]>();
		for (const touch of touches(versions, sheets, other)) {
			const name = touch.sheet.toLowerCase();
			const list = changes.get(name);
			if (list) list.push(touch);
			else changes.set(name, [touch]);
		}
		for (const [key, own] of moves) {
			const name = sheets[other]!.get(key)?.name;
			const theirs = found[1 - index]!.get(key);
			if (name === undefined || !theirs) continue;
			const list = changes.get(name.toLowerCase()) ?? [];
			for (const axis of ['rows', 'cols'] as const) {
				const span = wholeSpan(own[axis]);
				if (!span || !list.some((touch) => isHit(touch, axis, own, theirs))) continue;
				const block = blocks.get(key) ?? { sheet: key };
				block[axis] = joined(block[axis], span);
				blocks.set(key, block);
			}
		}
	}
	// Lines that the other version moved too go with the same decision.
	for (const block of blocks.values())
		for (const axis of ['rows', 'cols'] as const)
			for (const moves of block[axis] ? found : []) {
				const own = moves.get(block.sheet);
				const span = own && wholeSpan(own[axis]);
				if (span) block[axis] = joined(block[axis], span);
			}
	return { blocks: [...blocks.values()], sheets: moved };
}
