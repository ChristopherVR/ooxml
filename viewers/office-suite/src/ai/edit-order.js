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

/** Shown above a file's edits when {@link orderMatters}. */
export const ORDER_NOTE = 'Rows and columns are numbered as the edits above each one leave them.';
/** Whether an edit to the file follows one that moves its rows or columns. */
export function orderMatters(changes, documentId) {
	const own = changes.filter((change) => change.documentId === documentId);
	return own.slice(0, -1).some(movesCells);
}

/**
 * For each change, the earlier ones it only makes sense with: rows and columns that moved the cells
 * it names, the sheet it is on, or anything a formula could refer to. `added` gives the index of
 * the sheet each `addSheet` makes. Leaving out an edit leaves out those that need it.
 */
export function prerequisites(changes, added = []) {
	const direct = (later, earlier, sheetIndex) => {
		if (later.documentId !== earlier.documentId || earlier.type !== 'workbook') return false;
		const formula = formulasOf(later).some(({ input, named }) => named || input.startsWith('='));
		const moves = movesCells(earlier);
		if (formula) return moves || SHEETS.has(earlier.op) || earlier.op === 'setName';
		if (moves) return later.sheetIndex === earlier.sheetIndex && later.op !== 'renameSheet';
		if (MERGES.has(later.op) && MERGES.has(earlier.op))
			return later.sheetIndex === earlier.sheetIndex;
		// Sheet names must stay free, and the index of a later sheet counts the earlier ones.
		if (later.type === 'workbook' && SHEETS.has(later.op) && SHEETS.has(earlier.op)) return true;
		return earlier.op === 'addSheet' && later.sheetIndex === sheetIndex;
	};
	const needs = [];
	changes.forEach((later, i) => {
		const all = new Set();
		for (let j = 0; j < i; j++)
			if (direct(later, changes[j], added[j])) {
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
