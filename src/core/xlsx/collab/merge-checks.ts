// What a merged workbook must not have although no version has it: ranges over each other,
// two things with one name, references to what is gone. A merge that leads there is refused.
import { type CellRange, formatAddress, formatRange, rangesIntersect } from '../address';
import { forEachCell } from '../cells';
import type { Workbook, Worksheet } from '../model';
import { safeTokens } from '../formula/transform';
import { textsOf } from './merge-refs';

/** Ranges are compared pair by pair only up to this many of them. */
const MAX_RANGES = 2_000;
const key = (name: string | undefined) => (name ?? '').toLowerCase();

function* twice(names: Iterable<string>, what: string): Generator<string> {
	const seen = new Set<string>();
	for (const name of names) {
		if (seen.has(name)) yield `Two ${what} are named ${name}.`;
		seen.add(name);
	}
}

function* overlaps(sheet: Worksheet, ranges: readonly CellRange[]): Generator<string> {
	if (ranges.length > MAX_RANGES) {
		// A sweep over the rows is enough to tell whether any two touch.
		const active: CellRange[] = [];
		for (const range of [...ranges].sort((a, b) => a.start.row - b.start.row)) {
			for (let at = active.length - 1; at >= 0; at--)
				if (active[at]!.end.row < range.start.row) active.splice(at, 1);
			for (const other of active)
				if (rangesIntersect(range, other))
					yield `${sheet.name}: ${formatRange(range)} and ${formatRange(other)} overlap.`;
			active.push(range);
		}
		return;
	}
	for (const [at, range] of ranges.entries())
		for (const other of ranges.slice(at + 1))
			if (rangesIntersect(range, other))
				yield `${sheet.name}: ${formatRange(range)} and ${formatRange(other)} overlap.`;
}

/** The text that a table column has to have in its header cell. */
const headerText = (value: unknown) => String(value ?? '').replace(/\r\n?|_x000[ad]_/giu, '\n');

function* sheetProblems(sheet: Worksheet): Generator<string> {
	const arrays: CellRange[] = [];
	forEachCell(sheet, ({ arrayRange }) => {
		if (arrayRange) arrays.push(arrayRange);
	});
	const merged = new Set(sheet.merges);
	const tables = sheet.tables.map(({ range }) => range);
	yield* overlaps(sheet, [...sheet.merges, ...tables, ...arrays]);
	for (const range of [...sheet.merges, ...arrays])
		for (let { row } = range.start; row <= Math.min(range.end.row, range.start.row + 1000); row++)
			for (const [col, cell] of sheet.rows.get(row) ?? []) {
				if (col < range.start.col || col > range.end.col) continue;
				if (row === range.start.row && col === range.start.col) continue;
				// The results of an array formula are in the cells that it fills.
				const isFull = merged.has(range) && cell.value !== null && cell.value !== '';
				if (cell.formula !== undefined || isFull)
					yield `${sheet.name}!${formatAddress({ row, col })} is inside ${formatRange(range)}.`;
			}
	for (const { range, headerRow, columns, displayName } of sheet.tables)
		for (const [at, column] of headerRow ? columns.entries() : []) {
			const cell = sheet.rows.get(range.start.row)?.get(range.start.col + at);
			if (headerText(cell?.value) !== headerText(column.name))
				yield `The header of ${displayName} does not match its column ${column.name}.`;
		}
	yield* twice(
		sheet.tables.flatMap(({ displayName, columns }) =>
			columns.map(({ name }) => `${key(displayName)}[${key(name)}]`),
		),
		'columns',
	);
}

/** What formulas and objects can name: sheets, tables and defined names. */
const namesOf = (book: Workbook) => ({
	sheets: new Set(book.sheets.map(({ name }) => key(name))),
	words: new Set([
		...book.sheets.flatMap(({ tables }) => tables.map(({ displayName }) => key(displayName))),
		...book.definedNames.map(({ name }) => key(name)),
	]),
});

function* missingNames(book: Workbook, versions: readonly Workbook[]): Generator<string> {
	const own = namesOf(book);
	const all = versions.map(namesOf);
	const gone = (kind: 'sheets' | 'words') =>
		new Set(all.flatMap((names) => [...names[kind]]).filter((name) => !own[kind].has(name)));
	const [sheets, words] = [gone('sheets'), gone('words')];
	if (!sheets.size && !words.size) return;
	const seen = new Set<string>();
	function* check(value: unknown, where: string): Generator<string> {
		for (const text of textsOf(value)) {
			if (seen.has(text) || text.length > 8_192) continue;
			seen.add(text);
			const low = key(text);
			if (![...sheets, ...words].some((name) => low.includes(name.replace(/'/gu, "''")))) continue;
			for (const { kind, prefix, value: name } of safeTokens(text) ?? []) {
				if (prefix?.book !== undefined) continue;
				if (prefix?.sheet !== undefined && sheets.has(key(prefix.sheet)))
					yield `${where} refers to the removed sheet ${prefix.sheet}.`;
				if (kind === 'structured' && typeof name === 'string' && words.has(key(name)))
					yield `${where} refers to the removed table ${name}.`;
				if (kind === 'name' && typeof name === 'string' && words.has(key(name)))
					yield `${where} refers to the removed name ${name}.`;
			}
		}
	}
	for (const sheet of book.sheets) {
		const formulas: string[] = [];
		forEachCell(sheet, ({ formula }) => formula !== undefined && formulas.push(formula));
		yield* check(formulas, sheet.name);
		const charts = sheet.drawings.flatMap((drawing) =>
			drawing.kind === 'chart' && drawing.chartSpace ? [drawing.chartSpace] : [],
		);
		yield* check([sheet.conditionalFormats, sheet.dataValidations, charts], sheet.name);
	}
	yield* check(
		book.definedNames.map(({ formula }) => formula),
		'A defined name',
	);
}

/** What is wrong with a workbook, given the versions that say what there was to refer to. */
export function* problems(book: Workbook, versions: readonly Workbook[]): Generator<string> {
	if (!book.sheets.some(({ state, carriedSheet }) => state === 'visible' || carriedSheet))
		yield 'No sheet would be visible.';
	yield* twice(
		book.sheets.map(({ name }) => key(name)),
		'sheets',
	);
	yield* twice(
		[
			...book.sheets.flatMap(({ tables }) => tables.map(({ displayName }) => key(displayName))),
			...book.definedNames.flatMap(({ name, localSheet }) =>
				localSheet === undefined ? [key(name)] : [],
			),
		],
		'tables or names',
	);
	for (const sheet of book.sheets) yield* sheetProblems(sheet);
	const tableIds = new Set(book.sheets.flatMap(({ tables }) => tables.map(({ id }) => id)));
	for (const { name, source } of book.slicers?.caches ?? [])
		if (source.kind === 'table' && !tableIds.has(source.tableId))
			yield `The slicer ${name} has no table.`;
	yield* missingNames(book, versions);
}

/** The problems of the merged workbook that no version has. */
export function newProblems(merged: Workbook, versions: readonly Workbook[]): string[] {
	const found = new Set(problems(merged, versions));
	if (!found.size) return [];
	for (const version of versions)
		for (const known of problems(version, versions)) found.delete(known);
	return [...found];
}
