// The ids and names of the tables of a shared workbook. Two people who add a table at the same
// moment both take the next id and the next name there is, and a file, its slicers and its sheet
// views need them all to differ. What each table is called is worked out from the room alone, never
// from what a peer showed before, so everybody sees the same names whatever arrived first.
//
// The entries keep the names as they were written: undo then finds them, and nobody's edit of a table
// is lost for a name. What everybody sees instead is noted in `xlsx:meta`, and stays when the table
// that had the name first is renamed, deleted or taken back:
//   `tables:<entry key>`, `pivots:<entry key>` -> { <field>: [in the entry, shown] }
// A note counts while the entry has the value it is about.
import { formatAddress } from '../address';
import type { PivotTable, Table, TableColumn, Workbook, Worksheet } from '../model';
import { markDirty } from '../slicer/book';
import { numberColumns } from '../slicer/targets';
import { jsonText } from '../share/checks';
import { type PartIds, push } from './keyed';
import { numbering, numberName } from './numbering';
import { isRecord, setIfChanged, type SharedWorkbook } from './schema';
import { isInt, isText } from './setting-checks';
import type { SheetKeys } from './sheets';
import { asShared, showAs } from './shown-as';

type Identity = Pick<Table, 'id' | 'name' | 'displayName'>;
const IDENTITY = ['id', 'name', 'displayName'] as const;
const SOURCE = ['source'] as const;
const MAX_ID = 2 ** 32 - 1;

const pick = <T extends object, K extends keyof T>(from: T, fields: readonly K[]): Pick<T, K> =>
	Object.fromEntries(fields.map((field) => [field, from[field]])) as Pick<T, K>;
const same = <T extends object>(a: T, b: T): boolean =>
	Object.entries(a).every(([field, value]) => b[field as keyof T] === value);

/** What naming the tables reads of a room. */
export interface TableRoom {
	shared: Pick<SharedWorkbook, 'meta' | 'sheets' | 'names' | 'parts'>;
	keys: SheetKeys;
}

/** `own` with the values the room notes for them. */
function noted<T extends object>(meta: SharedWorkbook['meta'], key: string, own: T): T {
	const note = meta.get(key);
	const out = { ...own };
	for (const field of isRecord(note) ? (Object.keys(own) as (keyof T & string)[]) : []) {
		const pair = (note as Record<string, unknown>)[field];
		if (!Array.isArray(pair) || pair[0] !== own[field]) continue;
		if (field === 'id' ? isInt(pair[1], MAX_ID) : pair[1] && isText(pair[1], 255))
			out[field] = pair[1];
	}
	return out;
}

/** The entries of a list on the sheets of the room, in an order that never changes. */
function* entriesOf<T extends Table | PivotTable, K extends keyof T & string>(
	{ shared, keys }: TableRoom,
	part: 'tables' | 'pivots',
	fields: readonly K[],
) {
	const map = shared.parts[part];
	for (const key of [...map.keys()].sort()) {
		const cut = key.indexOf('/');
		const sheet = key.slice(0, cut);
		const entry = map.get(key);
		if (!shared.sheets.has(sheet) || !isRecord(entry) || !isRecord(entry.d)) continue;
		const own = pick(entry.d as unknown as T, fields);
		if (!fields.every((field) => field === 'id' || isText(own[field], 255))) continue;
		const item = keys.ids(sheet, part).byKey.get(key.slice(cut + 1)) as T | undefined;
		const note = `${part}:${key}`;
		yield { raw: entry.d, item, own, note, seen: noted(shared.meta, note, own) };
	}
}

/** Notes on `item` what it is shown as instead of `own`, so that writing it changes nothing. */
const show = (item: object, own: object, shown: object): void =>
	showAs(
		item,
		[['id'], ['name', 'displayName'], ['source']].map((fields) =>
			Object.fromEntries(
				fields
					.filter((field) => field in own)
					.map((field) => [field, [shown[field as never], own[field as never]]]),
			),
		),
	);

/** Takes an id or name of a kind (one character), unless another table has it. */
function take(taken: Set<string>, kind: string, value: string | number): boolean {
	const key = kind + String(value).toLowerCase();
	return !taken.has(key) && !!taken.add(key);
}

/**
 * Each of `list` with an id and names of its own: the first one with an id or a name keeps it, a
 * later one gets the first free id or number. None of `words` is given as a name. Formulas use the
 * display name, so that one stays when only the other name is taken.
 */
function distinct(
	list: readonly Identity[],
	taken: Set<string>,
	words: readonly string[],
): Identity[] {
	const out = list.map((item) => pick(item, IDENTITY));
	let free = 1;
	for (const item of out.filter(({ id }) => !isInt(id, MAX_ID) || !id || !take(taken, '#', id))) {
		while (!take(taken, '#', free)) free++;
		item.id = free;
	}
	const unnamed = out.flatMap((item) => {
		const shown = take(taken, '=', item.displayName);
		return shown && take(taken, ' ', item.name) ? [] : [{ item, shown }];
	});
	const number = numbering(
		new Set([...[...taken].map((key) => key.slice(1)), ...words.map((word) => word.toLowerCase())]),
		numberName,
	);
	for (const { item, shown } of unnamed) {
		item.name = number(item.displayName.replace(/\d+$/, '') || 'Table');
		if (!shown) item.displayName = item.name;
		take(taken, ' ', item.name);
		take(taken, '=', item.displayName);
	}
	return out;
}

/** The tables of the room as their entries say (`own`) and as everybody shows them (`next`). */
function tablesOf(room: TableRoom) {
	// Names people have seen come first: a table that arrives late never takes one of them.
	const rows = [...entriesOf<Table, keyof Identity>(room, 'tables', IDENTITY)].sort(
		(a, b) => Number(same(a.own, a.seen)) - Number(same(b.own, b.seen)),
	);
	const taken = new Set<string>();
	const words = [...room.shared.names.values()].flatMap((entry) =>
		isRecord(entry) && isText(entry.n, 255) ? [entry.n] : [],
	);
	const next = distinct(
		rows.map(({ seen }) => seen),
		taken,
		words,
	);
	return { rows: rows.map((row, i) => ({ ...row, next: next[i]! })), taken, words };
}
type SharedTable = ReturnType<typeof tablesOf>['rows'][number];

const headerOf = (columns: unknown): string =>
	jsonText(
		Array.isArray(columns) ? columns.map((column) => (isRecord(column) ? column.name : null)) : [],
	)!;

/** The PivotTables of the room with the name of the table each was made of. */
function sourcesOf(room: TableRoom, tables: readonly SharedTable[]) {
	const lower = (text: string): string => text.trim().toLowerCase();
	const named = (names: Identity, source: string) =>
		(['displayName', 'name'] as const).find((field) => lower(names[field]) === lower(source));
	const byName = new Map<string, SharedTable[]>();
	for (const table of tables)
		for (const { displayName, name } of [table.own, table.seen])
			for (const text of new Set([lower(displayName), lower(name)])) push(byName, text, table);
	return [...entriesOf<PivotTable, 'source'>(room, 'pivots', SOURCE)].map((row) => {
		const { raw, own, seen } = row;
		const from = seen.source;
		// The entry of the report can have the name its table was added with. Of the tables that had it,
		// the fields of the report tell which one it was made of.
		const all = byName.get(lower(from)) ?? [];
		const fields = jsonText(raw.fields);
		const table =
			(from === own.source
				? all.find((entry) => named(entry.own, from) && headerOf(entry.raw.columns) === fields)
				: undefined) ?? all.find((entry) => named(entry.seen, from));
		const field = table && (named(table.seen, from) ?? named(table.own, from))!;
		const moved = field && lower(table.next[field]) !== lower(from);
		return { ...row, next: { source: moved ? table.next[field] : from } };
	});
}

/**
 * Gives the tables of the workbook the ids and names the room gives them, and a PivotTable made of
 * a table that has another name here that name. Tables the room does not have come after its own.
 * Returns the sheets it changed.
 */
export function separateTables(workbook: Workbook, room?: TableRoom): Set<number> {
	const { rows, taken, words } = room
		? tablesOf(room)
		: { rows: [], taken: new Set<string>(), words: [] };
	const changed = new Set<object>();
	const known = new Set<object>();
	for (const { item, own, next } of [...rows, ...(room ? sourcesOf(room, rows) : [])]) {
		if (!item) continue;
		known.add(item);
		// One that differs from its entry was changed here, and that is still to be sent.
		if (!same(own, asShared(item, item) as typeof own)) continue;
		if (!same(next, item as typeof next)) {
			Object.assign(item, next);
			changed.add(item);
			if ('source' in item && item.partName !== undefined) item.dirty = true;
		}
		show(item, own, next);
	}
	const others = workbook.sheets.flatMap(({ tables }) => tables.filter((item) => !known.has(item)));
	const names = workbook.definedNames.map(({ name }) => name);
	for (const [i, next] of distinct(others, taken, [...words, ...names]).entries())
		if (!same(next, others.at(i)!)) changed.add(Object.assign(others.at(i)!, next));
	return new Set(
		workbook.sheets.flatMap(({ tables, pivotTables }, index) =>
			[...tables, ...(pivotTables ?? [])].some((item) => changed.has(item)) ? [index] : [],
		),
	);
}

/**
 * Notes in the room what the tables and the sources of PivotTables are shown as here, where the
 * entries alone say something else. Formulas may name them by now, so whatever becomes of the table
 * that had the name first, they keep it.
 */
export function noteNames(room: TableRoom): void {
	const { meta } = room.shared;
	for (const { item, own, note, seen } of [
		...entriesOf<Table, keyof Identity>(room, 'tables', IDENTITY),
		...entriesOf<PivotTable, 'source'>(room, 'pivots', SOURCE),
	]) {
		if (!item || same(seen, item as typeof seen)) continue;
		// What was changed here and is still to be sent is no name for another.
		if (!same(own, asShared(item, item) as typeof own)) continue;
		const pairs = Object.entries(own).flatMap(([field, value]) => {
			const shown = item[field as never];
			return shown === value ? [] : [[field, [value, shown]] as const];
		});
		setIfChanged(meta, note, pairs.length ? Object.fromEntries(pairs) : undefined);
		show(item, own, item);
	}
}

/** What a formula reads of the tables, to tell whether it has to be calculated again. */
export const tablesInFormulas = ({ sheets }: Workbook): string =>
	JSON.stringify(
		sheets.map(({ tables }) =>
			tables.map(({ name, displayName, range, headerRow, totalsRow, columns }) => [
				name,
				displayName,
				range,
				headerRow,
				totalsRow,
				columns.map((column) => column.name),
			]),
		),
	);

/**
 * The column of `next` that the column `id` of `table` is: the one with its name, or the one in its
 * place when another column still is where it was.
 */
function columnIn(table: Table, next: Table, id: number): TableColumn | undefined {
	const at = table.columns.findIndex(({ sourceId }) => sourceId === id);
	const { name } = table.columns[at] ?? {};
	return (
		next.columns.find((column) => column.name === name) ??
		(next.columns.some((column, i) => column.name === table.columns[i]?.name)
			? next.columns[at]
			: undefined)
	);
}

/**
 * The table of the room that each of `gone` became: one entry replaces a table of the file that was
 * changed since. A table that was renamed keeps its id, one that got another id keeps its name, and
 * another table can have taken either by now, so the table with the most in common is the one, of
 * those that `fits` allows.
 */
function successorsOf(
	gone: readonly Table[],
	fresh: readonly Table[],
	fits: (table: Table, next: Table) => boolean,
): Map<Table, Table> {
	const traits = (table: Table): string[] => {
		const { id, displayName } = asShared(table, pick(table, IDENTITY));
		return [
			displayName.toLowerCase(),
			String(id),
			formatAddress(table.range.start),
			headerOf(table.columns),
		];
	};
	const index = [0, 1, 2].map(() => new Map<string, Table[]>());
	const known = new Map(fresh.map((table) => [table, traits(table)]));
	for (const [table, own] of known) index.forEach((map, n) => push(map, own[n]!, table));
	const pairs = gone.flatMap((table) => {
		const own = traits(table);
		const near = new Set(index.flatMap((map, n) => map.get(own[n]!) ?? []));
		return [...near].flatMap((next) => {
			const [name, id, start, header] = known.get(next)!.map((trait, n) => trait === own[n]);
			if ((!name && !id && !(start && header)) || !fits(table, next)) return [];
			const likeness = [name, id, start, header].filter(Boolean).length;
			return [{ table, next, rank: likeness * 4 + Number(name) * 2 + Number(id) }];
		});
	});
	const out = new Map<Table, Table>();
	const used = new Set<Table>();
	for (const { table, next } of pairs.sort((a, b) => b.rank - a.rank))
		if (!out.has(table) && !used.has(next)) {
			out.set(table, next);
			used.add(next);
		}
	return out;
}

/**
 * Notes the table that each slicer and each sheet view of this peer filters. The function it
 * returns, called once the tables of the room were read and named, connects each of them to that
 * table again whatever its id is by then.
 */
export function holdTables(
	workbook: Workbook,
	idsOf: (sheet: Worksheet) => PartIds | undefined,
): () => void {
	type Filtering = { tableId?: number; column?: number };
	const { slicers: book, sheets } = workbook;
	const held: { ref: Filtering; sheet: Worksheet; table: Table; key: string | undefined }[] = [];
	const hold = (ref: Filtering, sheet: Worksheet | undefined, table: Table | undefined): void => {
		if (sheet && table) held.push({ ref, sheet, table, key: idsOf(sheet)?.byItem.get(table) });
	};
	for (const { source } of book?.caches ?? []) {
		if (source.kind !== 'table') continue;
		const at = ({ id }: Table) => id === source.tableId;
		const sheet = sheets.find(({ tables }) => tables.some(at));
		hold(source, sheet, sheet?.tables.find(at));
	}
	for (const sheet of sheets)
		for (const ref of [
			...(sheet.namedSheetViews ?? []).flatMap(({ filters }) => filters ?? []),
			...(sheet.activeNamedView?.defaults ?? []),
		])
			if (ref.tableId !== undefined)
				hold(
					ref,
					sheet,
					sheet.tables.find(({ id }) => id === ref.tableId),
				);
	if (!held.length) return () => undefined;
	const before = new Map(held.map(({ sheet }) => [sheet, [...sheet.tables]]));
	/** A table without the column of a slicer is not the one it filtered. */
	const fits = (table: Table, next: Table): boolean => {
		const columns = held.flatMap(({ ref, table: of }) => (of === table ? (ref.column ?? []) : []));
		return !columns.length || columns.some((id) => columnIn(table, next, id));
	};
	return () => {
		const tables = workbook.sheets.flatMap((sheet) => sheet.tables);
		const now = new Set<object | undefined>(tables);
		const taken = new Set(tables.map(({ id }) => id));
		const became = new Map(
			[...before].flatMap(([sheet, old]) => [
				...successorsOf(
					old.filter((table) => !now.has(table) && !idsOf(sheet)?.byItem.has(table)),
					sheet.tables.filter((table) => !old.includes(table)),
					fits,
				),
			]),
		);
		const moved = new Map<Filtering, Required<Filtering>>();
		for (const { ref, sheet, table, key } of held) {
			const next = (key === undefined ? table : idsOf(sheet)?.byKey.get(key)) as Table | undefined;
			let found = now.has(next) ? next : undefined;
			let { column = 0 } = ref;
			if (!found && key === undefined && (found = became.get(table)) && column) {
				const at = columnIn(table, found, column);
				if (at) numberColumns(found);
				else found = undefined;
				column = at?.sourceId ?? column;
			}
			// No table has id 0, so what filtered a table that is gone never filters another one.
			const tableId = found?.id ?? (taken.has(ref.tableId!) ? 0 : ref.tableId!);
			if (tableId !== ref.tableId || column !== (ref.column ?? 0))
				moved.set(ref, { tableId, column });
		}
		for (const { ref, sheet } of held) {
			const to = moved.get(ref);
			if (!to || 'kind' in ref) continue;
			ref.tableId = to.tableId;
			if (sheet.namedSheetViews) sheet.namedViewsChanged = true;
		}
		const next = book?.caches.map(({ source }) => moved.get(source as Filtering));
		if (workbook.slicers !== book || !next?.some(Boolean)) return;
		markDirty(workbook);
		for (const [i, { source }] of workbook.slicers!.caches.entries())
			if (source.kind === 'table') Object.assign(source, next[i]);
	};
}
