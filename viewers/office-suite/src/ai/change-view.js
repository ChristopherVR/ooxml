/**
 * How one proposed edit looks in a card and in the review panel: a plain line saying what it does,
 * then the text or cells before and after. `detail` comes from `describeChanges`; `step`, for a
 * spreadsheet, from the core's review (`XlsxEditStep` in ooxml-core/automation), which knows what
 * the cells hold at that point and what goes with the edit.
 */
import { cellsBefore, stepNotes } from './step-notes.js';
import { wordDiff } from './text-diff.js';
import { workbookTitle } from './workbook-edits.js';

const el = (tag, className, text) => {
	const node = document.createElement(tag);
	if (className) node.className = className;
	if (text !== undefined) node.textContent = text;
	return node;
};

/** The cells an edit types into, as `[address, before, after]`; `before` is undefined until known. */
function cellRows(change, detail, step) {
	const before = step ? cellsBefore(step) : (detail?.cells ?? []).map((cell) => cell.before);
	return change.cells.map((cell, i) => [cell.address.toUpperCase(), before[i], cell.input]);
}

function cellTable(rows) {
	const table = el('table', 'ai-cell-diff');
	table.innerHTML = '<thead><tr><th>Cell</th><th>Now</th><th>Proposed</th></tr></thead>';
	const body = table.appendChild(el('tbody'));
	for (const [address, before, after] of rows) {
		const row = body.appendChild(el('tr'));
		row.append(el('td', '', address));
		const now = row.appendChild(el('td'));
		if (before !== undefined) now.append(el('del', '', before || '(empty)'));
		row.appendChild(el('td')).append(el('ins', '', after || '(empty)'));
	}
	return table;
}

/** The same cells as short lines, for the narrow panel over the document. */
function cellLines(rows) {
	const diff = el('div', 'ai-diff');
	for (const [address, before, after] of rows) {
		const line = diff.appendChild(el('span'));
		line.append(el('b', '', address), ' ');
		if (before !== undefined) line.append(el('del', '', before || '(empty)'), ' ');
		line.append(el('ins', '', after || '(empty)'));
	}
	return diff;
}

const note = (text) => el('p', 'ai-change-note', text);

/** Where an edit applies, for its label. */
export const changePlace = (detail, step, index) =>
	(detail?.fixed ? undefined : step?.sheet) ?? detail?.where ?? `Edit ${index + 1}`;

/** One edit's body; `compact` lists cells as lines instead of a table. */
export function changeBody(change, detail, step, { compact = false } = {}) {
	if (change.type === 'cells') {
		const rows = cellRows(change, detail, step);
		const box = el('div');
		box.append(compact ? cellLines(rows) : cellTable(rows));
		if (step) box.append(...stepNotes(change, step).map(note));
		return box;
	}
	const box = el('div', 'ai-diff');
	const title = change.type === 'workbook' ? workbookTitle(change) : detail?.title;
	if (title) box.append(el('p', 'ai-change-title', title));
	if (change.type === 'workbook') {
		if (change.op === 'renameSheet' && (step?.sheet ?? detail?.before))
			box.append(wordDiff(step?.sheet ?? detail.before, change.name));
		if (step) box.append(...stepNotes(change, step).map(note));
		return box;
	}
	if (detail?.lines)
		for (const { kind, text } of detail.lines) {
			const line = box.appendChild(el('p', 'ai-change-line'));
			line.append(el('small', '', kind), ' ', el('ins', '', text));
		}
	else if (detail?.quote !== undefined) box.append(el('q', '', detail.quote));
	else if (detail) box.append(wordDiff(detail.before, detail.after));
	else if (change.text !== undefined) box.append(el('ins', '', change.text));
	else for (const { text } of change.paragraphs ?? []) box.append(el('p', '', text));
	if (detail?.note) box.append(note(detail.note));
	return box;
}
