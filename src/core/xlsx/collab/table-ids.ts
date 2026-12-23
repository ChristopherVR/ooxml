// The ids and names of the tables of a shared workbook. Two people who add a table at the same
// moment both take the next id and the next name there is, and a file, its slicers and its sheet
// views need them all to differ.
import type { Table, Workbook, Worksheet } from '../model';
import { markDirty } from '../slicer/book';
import type { PartIds } from './keyed';
import { numbering, numberName } from './numbering';
import { isInt } from './setting-checks';

/**
 * Gives each table with the id of one before it, or with none a file can hold, the first free id,
 * and one with a name of one before it the first free number. Every peer has the sheets and tables
 * in one order, so they agree. Returns the sheets it changed.
 */
export function separateTables(workbook: Workbook): Set<number> {
	return new Set([...separateIds(workbook), ...separateNames(workbook)]);
}

/** A formula that names both keeps its text, and so reads the first one, as it did before. */
function separateNames({ sheets, definedNames }: Workbook): number[] {
	const seen = new Set<string>();
	const others: { index: number; table: Table }[] = [];
	for (const [index, sheet] of sheets.entries())
		for (const table of sheet.tables) {
			const names = [table.name, table.displayName].map((name) => name.toLowerCase());
			if (names.some((name) => seen.has(name))) others.push({ index, table });
			else for (const name of names) seen.add(name);
		}
	for (const { name } of definedNames) seen.add(name.toLowerCase());
	const number = numbering(seen, numberName);
	for (const { table } of others)
		table.name = table.displayName = number(table.displayName.replace(/\d+$/, '') || 'Table');
	return others.map(({ index }) => index);
}

function separateIds(workbook: Workbook): number[] {
	const used = new Set<number>();
	const others: { sheet: Worksheet; index: number; table: Table }[] = [];
	for (const [index, sheet] of workbook.sheets.entries())
		for (const table of sheet.tables) {
			const { id } = table;
			if (!isInt(id, 2 ** 32 - 1) || !id || used.has(id)) others.push({ sheet, index, table });
			else used.add(id);
		}
	let free = 1;
	for (const { sheet, table } of others) {
		while (used.has(free)) free++;
		used.add(free);
		for (const view of sheet.namedSheetViews ?? [])
			for (const filter of view.filters ?? [])
				if (filter.tableId === table.id) filter.tableId = free;
		table.id = free;
	}
	return others.map(({ index }) => index);
}

/**
 * Notes the table each slicer of this peer filters. The function it returns, called once the tables
 * of the room were read, connects each slicer to that table again whatever its id is by then.
 */
export function holdSlicerTables(
	workbook: Workbook,
	idsOf: (sheet: Worksheet) => PartIds | undefined,
): () => void {
	const { slicers: book, sheets } = workbook;
	if (!book?.caches.some(({ source }) => source.kind === 'table')) return () => undefined;
	const tables = new Map<number, () => object | undefined>();
	for (const sheet of sheets) {
		const ids = idsOf(sheet);
		for (const table of sheet.tables) {
			const key = ids?.byItem.get(table);
			if (!tables.has(table.id))
				tables.set(table.id, () => (key === undefined ? table : ids?.byKey.get(key)));
		}
	}
	const held = book.caches.map(({ source }) =>
		source.kind === 'table' ? tables.get(source.tableId) : undefined,
	);
	return () => {
		const now = new Map<object, number>(
			workbook.sheets.flatMap((sheet) => sheet.tables.map((table) => [table, table.id] as const)),
		);
		const taken = new Set(now.values());
		const next = book.caches.map(({ source }, i) => {
			const table = held[i]?.();
			if (source.kind !== 'table' || !held[i]) return undefined;
			// No table has id 0, so a slicer whose table is gone never filters another one.
			return (table && now.get(table)) ?? (taken.has(source.tableId) ? 0 : source.tableId);
		});
		const moved = book.caches.some(
			({ source }, i) =>
				source.kind === 'table' && next[i] !== undefined && next[i] !== source.tableId,
		);
		if (!moved || workbook.slicers !== book) return;
		markDirty(workbook);
		for (const [i, { source }] of workbook.slicers.caches.entries())
			if (source.kind === 'table') source.tableId = next[i] ?? source.tableId;
	};
}
