import assert from 'node:assert/strict';
import { test } from 'node:test';
import { buildFile, inspect, preflightActions } from '../ai-operations.js';
import { describeChanges } from './diff.js';
import { slideText } from './draft-review.js';
import { fileName, outline, systemPrompt, summarize, validateCreate } from './protocol.js';

const chart = {
	type: 'column',
	categories: ['May', 'June'],
	series: [{ name: 'Orders', values: [26, 43] }],
};
const deck = {
	type: 'pptx',
	name: 'Pilot.pptx',
	slides: [
		{ title: 'Pilot', notes: 'private notes' },
		{ title: 'Orders', chart },
		{ title: 'Details', table: [['Change'], ['17']] },
	],
};

test('drafts expose real heading, table and run targets in the assistant view', async () => {
	const item = {
		type: 'docx',
		blocks: [
			{ type: 'heading', text: 'Orders' },
			{ type: 'table', rows: [['Month'], ['May']] },
		],
	};
	const content = await inspect({ kind: item.type, bytes: await buildFile(item) });
	assert.equal(content.paragraphs[0].style, 'Heading1');
	const target = content.paragraphs.find((p) => p.runs[0]?.text === 'May');
	assert.equal(target.cell.row, 1);
	assert.equal(target.cell.column, 0);
	assert.ok(target.cell.tableId);
	const change = {
		type: 'word_run',
		documentId: 'd',
		paragraphId: target.id,
		runIndex: 0,
		text: 'June',
	};
	assert.deepEqual(describeChanges([change], [{ id: 'd', content }]), [
		{ where: 'Table row 2, column 1', before: 'May', after: 'June' },
	]);
});

test('opening a workbook keeps the identifiers and labels shown on its draft card', async () => {
	const row = ['001237', '1/2', '10%', 'TRUE', 12.3, false, 0];
	const item = { type: 'xlsx', sheets: [{ name: 'Orders', rows: [row] }] };
	const content = await inspect({ kind: item.type, bytes: await buildFile(item) });
	assert.deepEqual(
		content.sheets[0].cells.map((cell) => cell.value),
		row,
	);
});

test('cached chart values and table cells can be reconciled without including speaker notes', async () => {
	const content = await inspect({ kind: 'pptx', bytes: await buildFile(deck) });
	assert.doesNotMatch(JSON.stringify(content), /private notes/);
	assert.partialDeepStrictEqual(
		content.slides[1].elements.find((e) => e.chart).chart.series,
		chart.series,
	);
	assert.deepEqual(
		content.slides[2].elements.find((e) => e.table).table.rows,
		deck.slides[2].table,
	);
	const [cover, slide] = content.slides;
	const target = slide.elements.find((e) => e.text === 'Orders');
	const change = {
		type: 'slide_run',
		documentId: 'd',
		slideIndex: 1,
		elementId: target.id,
		runIndex: 0,
		text: 'Monthly orders',
	};
	// A hidden slide leaves a gap. Resolve by the original slide index.
	const files = [{ id: 'd', content: { slides: [slide] } }];
	assert.equal(describeChanges([change], files)[0].before, target.text);
	assert.throws(() => describeChanges([{ ...change, slideIndex: cover.index }], files), /outside/);
});

test('rejects nonexistent targets, including a missing run on a known paragraph', () => {
	const files = [
		{
			id: 'd',
			content: {
				paragraphs: [{ id: 'p', runs: [{ text: 'Hello' }] }],
				pages: [{ id: 'pg', shapes: [{ id: 'A', children: [{ id: 'B', text: 'Step' }] }] }],
				sheets: [{ index: 0, name: 'Budget', cells: [] }],
				omitted: 'More cells left out.',
			},
		},
	];
	for (const change of [
		{ type: 'word_run', paragraphId: 'p', runIndex: 2 },
		{ type: 'word_run', paragraphId: 'missing', runIndex: 0 },
		{ type: 'shape_text', pageId: 'pg', shapeId: 'C' },
		{ type: 'cells', sheetIndex: 1, cells: [] },
	])
		assert.throws(() => describeChanges([{ ...change, documentId: 'd' }], files), /outside/);
	const [shape, sheet] = describeChanges(
		[
			{ documentId: 'd', type: 'shape_text', pageId: 'pg', shapeId: 'B', text: 'Revised' },
			{ documentId: 'd', type: 'cells', sheetIndex: 0, cells: [{ address: 'A1', input: '0' }] },
		],
		files,
	);
	assert.equal(shape.before, 'Step');
	// Not shown as empty: the core's review of the edit says what the cell holds.
	assert.ok(!('before' in sheet.cells[0]));
});

test('a very long cell does not hide later evidence or exhaust the request budget', async () => {
	const bytes = await buildFile({
		type: 'xlsx',
		sheets: [
			{
				name: 'Orders',
				rows: [
					['x'.repeat(4000), 43],
					[26, '=B1-A2'],
				],
			},
		],
	});
	const view = await inspect({ kind: 'xlsx', bytes }, 1000);
	assert.ok(JSON.stringify(view).length <= 1000);
	assert.match(view.omitted, /left out to fit/);
	assert.deepEqual(
		view.sheets[0].cells.map((c) => c.address),
		['B1', 'A2', 'B2'],
	);
});

test('a process draft opens with each step connected to the next', async () => {
	const item = { type: 'vsdx', name: 'Process.vsdx', steps: ['Receive', 'Check', 'Ship'] };
	validateCreate([item]);
	await preflightActions({ create: [item] });
	assert.equal(fileName(item), item.name);
	assert.equal(summarize(item), '3 connected steps');
	assert.deepEqual(outline(item), ['1. Receive', '2. Check', '3. Ship']);
	const view = await inspect({ kind: 'vsdx', bytes: await buildFile(item) });
	assert.deepEqual(
		view.pages[0].connectors.map((c) => c.toShapeId),
		['1', '2', '2', '3'],
	);
});

test('refuses malformed drafts before showing a button and respects the enabled capabilities', async () => {
	await assert.rejects(
		preflightActions({
			create: [{ ...deck, slides: [{ title: 'Bad', chart: { ...chart, categories: [] } }] }],
		}),
		/chart/,
	);
	const review = systemPrompt({}, {});
	assert.doesNotMatch(review, /ooxml-actions|word_run|\.pptx"/);
	const create = systemPrompt({}, { createFiles: true });
	assert.match(create, /"chart"/);
	assert.doesNotMatch(create, /word_run/);
	const edit = systemPrompt({}, { editFiles: true });
	assert.match(edit, /"documentId":"file-id","type":"word_run"/);
	assert.doesNotMatch(edit, /"chart"/);
});

test('a deck keeps its theme and the review lists the text of every kind of slide', async () => {
	const slides = [
		{ title: 'Cover', subtitle: 'Results', byline: 'Ana, July' },
		{ title: 'Figures', figures: [{ value: '43', label: 'Orders', detail: '26 in May' }] },
		{
			title: 'Options',
			columns: [
				{ heading: 'Extend', bullets: ['No setup'] },
				{ heading: 'Restart', bullets: ['New contract'] },
			],
		},
		{ title: 'Voices', quote: { text: 'It works.', attribution: 'A customer' } },
		{
			title: 'Steps',
			steps: [{ title: 'Train', when: 'July' }, { title: 'Open' }, { title: 'Review' }],
		},
	];
	const text = slides.map((slide) => JSON.stringify(slideText(slide)));
	const expected = [
		['Results', 'Ana, July'],
		['43 Orders', '26 in May'],
		['Extend', 'No setup', 'Restart', 'New contract'],
		['It works.', 'A customer'],
		['July: Train', 'Open', 'Review'],
	];
	expected.forEach((words, i) => words.forEach((word) => assert.ok(text[i].includes(word), word)));

	const item = { type: 'pptx', name: 'Pilot.pptx', theme: 'forest', slides };
	await preflightActions({ create: [item] });
	const shown = JSON.stringify(await inspect({ kind: 'pptx', bytes: await buildFile(item) }));
	for (const word of ['Ana, July', '26 in May', 'Restart', 'A customer', 'Train'])
		assert.ok(shown.includes(word), word);
	await assert.rejects(preflightActions({ create: [{ ...item, theme: 'neon' }] }), /theme/);
});
