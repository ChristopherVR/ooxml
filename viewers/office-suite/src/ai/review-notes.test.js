import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createXlsxFromSheets } from 'ooxml-core/automation';
import { createEditSession, loadXlsx, saveXlsx } from 'ooxml-core/xlsx';
import { createDocument, saveDocx } from 'ooxml-core/docx';
import { inspect, prepareChanges, reviewSpreadsheet, validateChanges } from '../ai-operations.js';
import { changeBody } from './change-view.js';
import { describeChanges } from './diff.js';
import { prerequisites } from './edit-order.js';
import { stepNotes } from './step-notes.js';
import { effectsView } from './text-diff.js';

const PNG = Uint8Array.from(
	Buffer.from(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
		'base64',
	),
);
const ref = { id: 'd1', kind: 'xlsx', name: 'list.xlsx', revision: 1 };
const op = (name, rest) => ({
	documentId: 'd1',
	type: 'workbook',
	op: name,
	sheetIndex: 0,
	...rest,
});
const cells = (...list) => ({
	documentId: 'd1',
	type: 'cells',
	sheetIndex: 0,
	cells: list.map(([address, input]) => ({ address, input })),
});
const range = (row, col, toRow, toCol) => ({
	start: { row, col },
	end: { row: toRow, col: toCol },
});
/** Four rows of a name and a number, then what `edit` makes of them. */
async function book(edit) {
	const rows = [
		['Name', 'Cost'],
		['a', 1],
		['b', 2],
		['c', 3],
	];
	const workbook = await loadXlsx(await createXlsxFromSheets([{ name: 'S', rows }]));
	edit(createEditSession(workbook));
	return { ...ref, bytes: await saveXlsx(workbook) };
}
async function notes(doc, ...changes) {
	validateChanges(changes, [ref]);
	const { steps } = await reviewSpreadsheet(changes, doc);
	return changes.map((change, i) => stepNotes(change, steps[i]));
}

/** Just enough of a page for the parts of a card made here. */
function withPage(run) {
	class Node {
		children = [];
		own = '';
		append(...nodes) {
			this.children.push(...nodes);
		}
		appendChild(node) {
			this.children.push(node);
			return node;
		}
		set textContent(text) {
			this.own = text;
		}
		get textContent() {
			return this.own + this.children.map((c) => c.textContent ?? c).join(' ');
		}
		get tags() {
			return this.children.flatMap((c) => [c.tag, ...(c.tags ?? [])]);
		}
	}
	const before = globalThis.document;
	const createElement = (tag) => Object.assign(new Node(), { tag });
	globalThis.document = { createElement, createDocumentFragment: createElement };
	try {
		return run();
	} finally {
		if (before === undefined) delete globalThis.document;
		else globalThis.document = before;
	}
}

test('typed cells need the number format and the split of merged cells before them', () => {
	const needs = (...changes) => prerequisites(changes).map((set) => [...set]);
	const text = op('format', { range: 'A1:B9', style: { numberFormat: '@' } });
	const formats = op('clear', { range: 'B2', what: 'formats' });
	const unmerge = op('unmerge', { range: 'A1:C1' });
	for (const earlier of [text, formats, unmerge]) {
		const inside = cells([earlier === formats ? '$b$2' : 'b1', '1']);
		assert.deepEqual(needs(earlier, inside), [[], [0]]);
		assert.deepEqual(needs(earlier, cells(['b1', '=1+1'], ['b2', '=2'])), [[], [0]]);
		assert.deepEqual(needs(earlier, cells(['D20', '1'])), [[], []]);
		assert.deepEqual(needs(earlier, { ...inside, sheetIndex: 1 }), [[], []]);
		// After rows moved, the addresses no longer compare.
		const move = op('insertRows', { row: 1, count: 1 });
		assert.deepEqual(needs(earlier, move, cells(['D20', '1'])), [[], [], [0, 1]]);
	}
	const bold = op('format', { range: 'A1', style: { bold: true } });
	assert.deepEqual(needs(bold, op('clear', { range: 'A1' }), cells(['A1', '1'])), [[], [], []]);
	assert.deepEqual(needs(formats, op('merge', { range: 'B2:C2' })), [[], [0]]);
});

test('a card says when a cell does not hold what is typed', async () => {
	const table = await book((session) => session.createTable(0, range(0, 0, 3, 1), true));
	const typed = cells(['A1', 'Cost'], ['B2', '5']);
	assert.deepEqual(await notes(table, typed), [
		['A1 will hold "Cost2" instead of what is typed here.'],
	]);
	const { steps } = await reviewSpreadsheet([typed], table);
	const body = withPage(() => changeBody(typed, undefined, steps[0]).textContent);
	assert.match(body, /A1 will hold "Cost2" instead/);
	assert.deepEqual(await notes(table, cells(['A1', ''])), [['A1 will still hold "Name".']]);
	assert.deepEqual(await notes(table, op('clear', { range: 'A1:A2' })), [
		['Removes 1 filled cell: A2 "a".', 'A1 will still hold "Name".'],
	]);

	const merged = await book((session) => session.merge(0, range(5, 0, 5, 2), 'merge'));
	assert.deepEqual(await notes(merged, cells(['A6', 'x'], ['b6', 'y'])), [
		['B6 is inside a merged cell, so what is typed there will not show.'],
	]);
	assert.deepEqual(await notes(merged, op('clear', { range: 'A6', what: 'formats' })), [
		['Splits 1 merged cell.'],
	]);
});

test('pictures and charts that go or break are named', async () => {
	const at = (row, col) => ({ row, col, rowOffset: 0, colOffset: 0 });
	const doc = await book((session) => {
		session.addChart(0, {
			anchor: { from: at(1, 4), to: at(2, 6) },
			chartType: 'column',
			showLegend: false,
			series: [{ valuesRef: 'S!$B$2:$B$3', categories: [], values: [] }],
		});
		session.addCellPicture(0, { row: 1, col: 2 }, PNG, 'logo');
	});
	assert.deepEqual(await notes(doc, op('deleteRows', { row: 2, count: 2 })), [
		[
			'Removes 5 filled cells: A2 "a", B2 "1", C2 a picture, A3 "b", B3 "2".',
			'Removes 1 picture, chart or shape.',
			'Breaks 1 chart series.',
		],
	]);
});

test('names Excel keeps for itself, or that a table has, are refused', async () => {
	const name = (value) => op('setName', { name: value, formula: 'S!$A$1', sheetIndex: undefined });
	assert.throws(() => validateChanges([name('_XLNM.Print_Area')], [ref]), /keeps for itself/);
	const doc = await book((session) => session.createTable(0, range(0, 0, 3, 1), true));
	await assert.rejects(reviewSpreadsheet([name('table1')], doc), /table is already named table1/);
});

test('cells that could not all be compared are not shown as an empty list', () => {
	const none = withPage(() => effectsView({ effects: [], more: 1 }));
	assert.match(none.textContent, /more cells than this card can check/);
	assert.deepEqual(none.tags, ['p']);
	const effect = { where: 'S', address: 'A1', before: '1', after: '2' };
	const some = withPage(() => effectsView({ effects: [effect], more: 1 }));
	assert.match(some.textContent, /more than 1 other cell,/);
	assert.ok(some.tags.includes('table'));
});

test('a card names what a Word paragraph holds besides text', async () => {
	const model = createDocument();
	const symbol = { text: '\uF0E0', symbol: { font: 'Wingdings', char: 'F0E0' } };
	model.blocks = [
		[{ text: '', break: 'page' }],
		[{ text: 'Intro' }, { text: '', break: 'column' }],
		[symbol],
		[{ text: '' }],
	].map((runs, i) => ({ type: 'paragraph', id: `p${i}`, runs }));
	const doc = { ...ref, kind: 'docx', bytes: await saveDocx(model) };
	const content = await inspect(doc);
	assert.equal(content.paragraphs[0].runs[0].holds, 'a page break');
	const word = (type, i, rest) => ({
		documentId: 'd1',
		type,
		paragraphId: content.paragraphs[i].id,
		...rest,
	});
	const describe = (...changes) => describeChanges(changes, [{ id: 'd1', content }]);
	const deletions = describe(...[0, 1, 2, 3].map((i) => word('word_delete', i)));
	assert.deepEqual(
		deletions.map((detail) => [detail.title, detail.note]),
		[
			['Delete a paragraph that holds only a page break', undefined],
			['Delete this paragraph', 'It also holds a column break.'],
			['Delete a paragraph that holds only a symbol', undefined],
			['Delete an empty paragraph', undefined],
		],
	);
	const shown = withPage(() => changeBody(word('word_delete', 1), deletions[1]).textContent);
	assert.match(shown, /It also holds a column break/);
	const paragraphs = [{ text: 'New' }];
	assert.equal(
		describe(word('word_insert', 0, { paragraphs }))[0].where,
		'After a paragraph with a page break',
	);
	const typed = word('word_run', 0, { runIndex: 0, text: 'NEW' });
	assert.throws(() => describe(typed), /in place of a page break/);
	await assert.rejects(prepareChanges([typed], [doc]), /no text to replace/);
});
