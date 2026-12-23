// The ids and names of the tables of a shared workbook. Two people who add a table at the same
// moment both take the next id and the next name there is, and a file, its slicers and its sheet
// views need them all to differ. What each table is called is worked out from the entries of the
// room alone, never from what a peer showed before, so everybody sees the same names whatever
// arrived first. The entries keep the names as they were written: undo then finds them.
import { formatAddress } from '../address';
import type { PivotTable, Table, Workbook, Worksheet } from '../model';
import { markDirty } from '../slicer/book';
import { type PartIds, push } from './keyed';
import { numbering, numberName } from './numbering';
import { isRecord, type SharedWorkbook } from './schema';
import { isInt, isText } from './setting-checks';
import { asShared, showAs } from './shown-as';

interface Identity {
	id: number;
	name: string;
	displayName: string;
}
const identityOf = ({ id, name, displayName }: Identity): Identity => ({ id, name, displayName });
const same = (a: Identity, b: Identity): boolean =>
	a.id === b.id && a.name === b.name && a.displayName === b.displayName;

/** What naming the tables reads of a room. */
export interface TableRoom {
	shared: Pick<SharedWorkbook, 'sheets' | 'names' | 'parts'>;
	/** The items of a list that this peer has for the entries of a sheet. */
	ids: (sheetKey: string, part: 'tables' | 'pivots') => PartIds;
}

/** The entries of a list on the sheets of the room, in an order that never changes. */
function* entriesOf<T extends object>({ shared, ids }: TableRoom, part: 'tables' | 'pivots') {
	const map = shared.parts[part];
	for (const key of [...map.keys()].sort()) {
		const cut = key.indexOf('/');
		const sheet = key.slice(0, cut);
		const entry = map.get(key);
		if (!shared.sheets.has(sheet) || !isRecord(entry) || !isRecord(entry.d)) continue;
		const item = ids(sheet, part).byKey.get(key.slice(cut + 1)) as T | undefined;
		const send = (fields: object): void =>
			void map.set(key, { ...entry, d: { ...(entry.d as object), ...fields } });
		yield { raw: entry.d, item, send };
	}
}

interface Taken {
	ids: Set<number>;
	names: Set<string>;
}

/**
 * Each of `list` with an id and a name of its own: the first one with an id or a name keeps it, a
 * later one gets the first free id or number. None of `words` is given as a name.
 */
function distinct(list: readonly Identity[], taken: Taken, words: readonly string[]): Identity[] {
	const out = list.map(identityOf);
	const unnumbered = out.filter(({ id }) => {
		if (!isInt(id, 2 ** 32 - 1) || !id || taken.ids.has(id)) return true;
		taken.ids.add(id);
		return false;
	});
	let free = 1;
	for (const item of unnumbered) {
		while (taken.ids.has(free)) free++;
		item.id = free;
		taken.ids.add(free);
	}
	const unnamed = out.filter(({ name, displayName }) => {
		const own = [name.toLowerCase(), displayName.toLowerCase()];
		if (own.some((text) => taken.names.has(text))) return true;
		for (const text of own) taken.names.add(text);
		return false;
	});
	const number = numbering(
		new Set([...taken.names, ...words.map((word) => word.toLowerCase())]),
		numberName,
	);
	for (const item of unnamed) {
		item.name = item.displayName = number(item.displayName.replace(/\d+$/, '') || 'Table');
		taken.names.add(item.name.toLowerCase());
	}
	return out;
}

/** The tables of the room as their entries say (`own`) and as everybody shows them (`next`). */
function tablesOf(room: TableRoom) {
	const rows = [...entriesOf<Table>(room, 'tables')].flatMap((row) => {
		const { id, name, displayName } = row.raw;
		return isText(name, 255) && isText(displayName, 255)
			? [{ ...row, own: { id: id as number, name, displayName } }]
			: [];
	});
	const taken: Taken = { ids: new Set(), names: new Set() };
	const words = [...room.shared.names.values()].flatMap((entry) =>
		isRecord(entry) && isText(entry.n, 255) ? [entry.n] : [],
	);
	const next = distinct(
		rows.map(({ own }) => own),
		taken,
		words,
	);
	return { rows: rows.map((row, i) => ({ ...row, next: next[i]! })), taken, words };
}
type SharedTable = ReturnType<typeof tablesOf>['rows'][number];

const headerOf = (columns: unknown): string =>
	JSON.stringify(
		Array.isArray(columns) ? columns.map((column) => (isRecord(column) ? column.name : null)) : [],
	);

/** The PivotTables of the room with the name of the table each was made of. */
function sourcesOf(room: TableRoom, tables: readonly SharedTable[]) {
	const byName = new Map<string, SharedTable[]>();
	for (const table of tables)
		for (const name of new Set([table.own.name.toLowerCase(), table.own.displayName.toLowerCase()]))
			push(byName, name, table);
	return [...entriesOf<PivotTable>(room, 'pivots')].flatMap((row) => {
		const own = row.raw.source;
		if (!isText(own, 1024)) return [];
		const named = byName.get(own.trim().toLowerCase()) ?? [];
		// Of two tables with one name, the fields of the report tell which one it was made of.
		const table =
			named.length > 1
				? named.find(({ raw }) => headerOf(raw.columns) === JSON.stringify(row.raw.fields))
				: named[0];
		const renamed = table && table.next.name !== table.own.name;
		return [{ ...row, own, next: renamed ? table.next.name : own }];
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
		: { rows: [], taken: { ids: new Set<number>(), names: new Set<string>() }, words: [] };
	const changed = new Set<object>();
	const give = (table: Table, next: Identity): void => {
		if (same(table, next)) return;
		Object.assign(table, next);
		changed.add(table);
	};
	const known = new Set<Table>();
	for (const { item, own, next } of rows) {
		if (!item) continue;
		known.add(item);
		// One that differs from its entry was changed here, and that is still to be sent.
		if (!same(asShared(item, identityOf(item)), own)) continue;
		give(item, next);
		showAs(item, [
			{ id: [next.id, own.id] },
			{ name: [next.name, own.name], displayName: [next.displayName, own.displayName] },
		]);
	}
	const others = workbook.sheets.flatMap(({ tables }) => tables.filter((item) => !known.has(item)));
	const names = workbook.definedNames.map(({ name }) => name);
	for (const [i, next] of distinct(others, taken, [...words, ...names]).entries())
		give(others[i]!, next);
	for (const { item, own, next } of room ? sourcesOf(room, rows) : []) {
		if (!item || asShared(item, { source: item.source }).source !== own) continue;
		if (item.source !== next) {
			item.source = next;
			if (item.partName !== undefined) item.dirty = true;
			changed.add(item);
		}
		showAs(item, [{ source: [next, own] }]);
	}
	return new Set(
		workbook.sheets.flatMap(({ tables, pivotTables }, index) =>
			[...tables, ...(pivotTables ?? [])].some((item) => changed.has(item)) ? [index] : [],
		),
	);
}

/**
 * After an edit here: when the entries alone would now give a table another name than people see (the
 * other table of that name was renamed or deleted, say), the names they see are sent for good, with
 * the edit. Formulas may name them by now.
 */
export function keepTableNames(room: TableRoom): void {
	const { rows } = tablesOf(room);
	if (rows.every(({ item, next }) => !item || same(item, next))) return;
	const sources = sourcesOf(room, rows);
	for (const { item, own, send } of rows)
		if (item && !same(item, own)) {
			send(identityOf(item));
			showAs(item, []);
		}
	for (const { item, own, send } of sources)
		if (item && item.source !== own) {
			send({ source: item.source });
			showAs(item, []);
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
 * The table of the room that each of `gone` became: one entry replaces a table of the file that was
 * changed since. A table that was renamed keeps its id, one that got another id keeps its name, and
 * another table can have taken either by now, so the table with the most in common is the one.
 */
function successorsOf(gone: readonly Table[], fresh: readonly Table[]): Map<Table, Table> {
	const traits = (table: Table): string[] => {
		const { id, displayName } = asShared(table, identityOf(table));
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
			if (!name && !id && !(start && header)) return [];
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
	type Filtering = { tableId?: number };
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
	return () => {
		const tables = workbook.sheets.flatMap((sheet) => sheet.tables);
		const now = new Set<object | undefined>(tables);
		const taken = new Set(tables.map(({ id }) => id));
		const became = new Map(
			[...before].flatMap(([sheet, old]) => [
				...successorsOf(
					old.filter((table) => !now.has(table) && !idsOf(sheet)?.byItem.has(table)),
					sheet.tables.filter((table) => !old.includes(table)),
				),
			]),
		);
		const moved = new Map<Filtering, number>();
		for (const { ref, sheet, table, key } of held) {
			const next = (key === undefined ? table : idsOf(sheet)?.byKey.get(key)) as Table | undefined;
			const found = now.has(next) ? next : key === undefined ? became.get(table) : undefined;
			// No table has id 0, so what filtered a table that is gone never filters another one.
			const id = found?.id ?? (taken.has(ref.tableId!) ? 0 : ref.tableId!);
			if (id !== ref.tableId) moved.set(ref, id);
		}
		for (const { ref, sheet } of held) {
			const id = moved.get(ref);
			if (id === undefined || 'kind' in ref) continue;
			ref.tableId = id;
			if (sheet.namedSheetViews) sheet.namedViewsChanged = true;
		}
		const next = book?.caches.map(({ source }) => moved.get(source as Filtering));
		if (workbook.slicers !== book || !next?.some((id) => id !== undefined)) return;
		markDirty(workbook);
		for (const [i, { source }] of workbook.slicers!.caches.entries())
			if (source.kind === 'table') source.tableId = next[i] ?? source.tableId;
	};
}
