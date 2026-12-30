/**
 * What the core's review of a spreadsheet edit (`XlsxEditStep` in ooxml-core/automation) means in
 * plain words: what the cells held, what goes with the edit and what does not turn out as typed.
 */
import { formulaText } from './workbook-edits.js';

const LISTED = 8;
const plural = (n, one, many = `${one}s`) => `${n} ${n === 1 ? one : many}`;
const clip = (text) => (text.length > 40 ? `${text.slice(0, 40).trimEnd()}...` : text);
const list = (names) => names.join(', ');

const heldText = ({ formula, text, value, picture }) =>
	formula !== undefined ? `=${formula}` : picture ? '(picture)' : text || String(value ?? '');
const quoted = (cell) =>
	cell.picture && cell.formula === undefined ? 'a picture' : `"${clip(heldText(cell))}"`;
/** What the cells a `cells` change types into held, in order. */
export const cellsBefore = (step) => (step.cells ?? []).map(heldText);

/** What each cell of the step's results holds instead of what the edit writes. */
function resultNotes({ results, resultCount }, inputs) {
	const notes = results.slice(0, LISTED).map((cell) => {
		if (!inputs.get(cell.address)) return `${cell.address} will still hold ${quoted(cell)}.`;
		return heldText(cell)
			? `${cell.address} will hold ${quoted(cell)} instead of what is typed here.`
			: `${cell.address} will stay empty.`;
	});
	const rest = resultCount - notes.length;
	if (rest > 0) notes.push(`So will ${plural(rest, 'more cell')} not hold what this edit writes.`);
	return notes;
}

/** What else a person should know before approving a spreadsheet change: above all, what is lost. */
export function stepNotes(change, step) {
	const notes = [];
	const add = (count, note) => count && notes.push(note);
	if (step.lostCount) {
		const named = step.lost.slice(0, LISTED).map((cell) => `${cell.address} ${quoted(cell)}`);
		const rest = step.lostCount - named.length;
		notes.push(
			`Removes ${plural(step.lostCount, 'filled cell')}: ${list(named)}${rest > 0 ? ` and ${rest} more` : ''}.`,
		);
	}
	add(step.lostComments, `Removes ${plural(step.lostComments, 'comment')}.`);
	add(
		step.lostDrawings,
		`Removes ${plural(step.lostDrawings, 'picture, chart or shape', 'pictures, charts or shapes')}.`,
	);
	add(
		step.lostTables.length,
		`Removes the table${step.lostTables.length === 1 ? '' : 's'} ${list(step.lostTables)}.`,
	);
	add(step.splitMerges, `Splits ${plural(step.splitMerges, 'merged cell')}.`);
	add(
		step.brokenNames.length,
		`Breaks ${plural(step.brokenNames.length, 'defined name')}: ${list(step.brokenNames)}.`,
	);
	add(step.brokenSeries, `Breaks ${plural(step.brokenSeries, 'chart series', 'chart series')}.`);
	notes.push(
		...resultNotes(
			step,
			new Map((change.cells ?? []).map((c) => [c.address.trim().toUpperCase(), c.input.trim()])),
		),
	);
	add(
		step.covered.length,
		`${list(step.covered.slice(0, LISTED))}${step.covered.length > LISTED ? ' and others' : ''} ${step.covered.length === 1 ? 'is' : 'are'} inside a merged cell, so what is typed there will not show.`,
	);
	if (change.op === 'setName' && step.previousFormula !== undefined)
		notes.push(`It is ${formulaText(step.previousFormula)} now.`);
	return notes;
}
