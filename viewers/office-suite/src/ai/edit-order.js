/**
 * Which proposed spreadsheet edits only make sense together. Each edit names cells and sheets as
 * the edits before it leave them, so leaving one out can point a later one at the wrong place.
 */
import { formulasOf } from './workbook-edits.js';

const MOVES = new Set(['insertRows', 'deleteRows', 'insertColumns', 'deleteColumns']);
const SHEETS = new Set(['addSheet', 'renameSheet']);
const MERGES = new Set(['merge', 'unmerge']);
/** Whether later addresses on the sheet depend on this edit. */
const movesCells = (change) => change.type === 'workbook' && MOVES.has(change.op);

const column = (letters) => [...letters].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
/** The corners of an A1 address or range as `[left, top, right, bottom]`; undefined if unreadable. */
function corners(ref) {
	const match = /^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/u.exec(
		String(ref).replace(/[\s$]/gu, '').toUpperCase(),
	);
	if (!match) return undefined;
	const [, a, b, c = a, d = b] = match;
	const [x, y] = [
		[column(a), column(c)],
		[+b, +d],
	];
	return [Math.min(...x), Math.min(...y), Math.max(...x), Math.max(...y)];
}
function overlaps(one, other) {
	const [a, b] = [corners(one), corners(other)];
	return !a || !b || (a[0] <= b[2] && b[0] <= a[2] && a[1] <= b[3] && b[1] <= a[3]);
}
/** Whether what is typed in the edit's range is read or shown differently without it. */
const readsCells = ({ type, op, style, what }) =>
	type === 'workbook' &&
	(op === 'unmerge' ||
		(op === 'format' && style.numberFormat !== undefined) ||
		(op === 'clear' && what === 'formats'));

/** Shown above a file's edits when {@link orderMatters}. */
export const ORDER_NOTE = 'Rows and columns are numbered as the edits above each one leave them.';
/** Whether an edit to the file follows one that moves its rows or columns. */
export function orderMatters(changes, documentId) {
	const own = changes.filter((change) => change.documentId === documentId);
	return own.slice(0, -1).some(movesCells);
}

/**
 * For each change, the earlier ones it only makes sense with: rows and columns that moved the cells
 * it names, the sheet it is on, the number format or the split of merged cells that what it types
 * relies on, or anything a formula could refer to. `added` gives the index of
 * the sheet each `addSheet` makes. Leaving out an edit leaves out those that need it.
 */
export function prerequisites(changes, added = []) {
	/** Whether `later` types into the range of `earlier`; between them, rows or columns may move. */
	const typesInto = (later, earlier, between) =>
		later.type === 'cells' &&
		later.sheetIndex === earlier.sheetIndex &&
		(between.some((c) => c.documentId === later.documentId && movesCells(c)) ||
			later.cells.some((cell) => overlaps(cell.address, earlier.range)));
	const direct = (later, earlier, sheetIndex, between) => {
		if (later.documentId !== earlier.documentId || earlier.type !== 'workbook') return false;
		if (readsCells(earlier) && typesInto(later, earlier, between)) return true;
		const formula = formulasOf(later).some(({ input, named }) => named || input.startsWith('='));
		const moves = movesCells(earlier);
		if (formula) return moves || SHEETS.has(earlier.op) || earlier.op === 'setName';
		if (moves) return later.sheetIndex === earlier.sheetIndex && later.op !== 'renameSheet';
		const splits = earlier.op === 'clear' && earlier.what === 'formats';
		if (MERGES.has(later.op) && (MERGES.has(earlier.op) || splits))
			return later.sheetIndex === earlier.sheetIndex;
		// Sheet names must stay free, and the index of a later sheet counts the earlier ones.
		if (later.type === 'workbook' && SHEETS.has(later.op) && SHEETS.has(earlier.op)) return true;
		return earlier.op === 'addSheet' && later.sheetIndex === sheetIndex;
	};
	const needs = [];
	changes.forEach((later, i) => {
		const all = new Set();
		for (let j = 0; j < i; j++)
			if (direct(later, changes[j], added[j], changes.slice(j + 1, i))) {
				all.add(j);
				for (const k of needs[j]) all.add(k);
			}
		needs.push(all);
	});
	return needs;
}

/**
 * The choice after turning edit `index` on or off: turning one off turns off those that need it,
 * and turning one on turns on the ones it needs. `also` lists the others that changed.
 */
export function choose(needs, chosen, index, on) {
	const next = chosen.map((value, i) => {
		if (i === index) return on;
		if (on) return value || needs[index].has(i);
		return value && !needs[i].has(index);
	});
	return {
		chosen: next,
		also: next.flatMap((v, i) => (i !== index && v !== chosen[i] ? [i] : [])),
	};
}

/** Says which other edits {@link choose} changed, by their numbers in the list. */
export function choiceNote(also, on) {
	if (!also.length) return '';
	const numbers = also.map((i) => i + 1);
	const names =
		numbers.length === 1
			? `Edit ${numbers[0]}`
			: `Edits ${numbers.slice(0, -1).join(', ')} and ${numbers.at(-1)}`;
	return on
		? `${names} ${also.length === 1 ? 'is' : 'are'} also included, because this edit depends on ${also.length === 1 ? 'it' : 'them'}.`
		: `${names} ${also.length === 1 ? 'is' : 'are'} also left out, because ${also.length === 1 ? 'it depends' : 'they depend'} on this edit.`;
}
