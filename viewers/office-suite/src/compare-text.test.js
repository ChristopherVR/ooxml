import assert from 'node:assert/strict';
import test from 'node:test';
import { compareText } from './compare-text.js';

test('the workshop comparison shows both the price edit and its effect on the budget', async () => {
	const { createEditSession, loadXlsx, saveXlsx } = await import('ooxml-core/xlsx');
	const { workshopFiles } = await import('./workshop-project.js');
	const original = await workshopFiles.find((f) => f.kind === 'xlsx').make();
	const session = createEditSession(await loadXlsx(original));
	session.setCellInput(0, 3, 2, '140');
	const { items, partial } = await compareText('xlsx', original, await saveXlsx(session.workbook));
	assert.equal(partial, false);
	const changes = Object.fromEntries(items.map((i) => [i.location.split('!').at(-1), i]));
	assert.equal(changes.C4.before, '135');
	assert.equal(changes.C4.after, '140');
	assert.match(changes.C10.before, /^270 .*SUM/);
	assert.match(changes.C10.after, /^275 .*SUM/);
	assert.match(changes.D10.after, /^75 /);
});

test('the workbook comparison omits hidden cells and limits the result to 24 locations', async () => {
	const { createXlsxFromSheets } = await import('ooxml-core/automation');
	const { loadXlsx, saveXlsx } = await import('ooxml-core/xlsx');
	async function build(tag) {
		const book = await loadXlsx(
			await createXlsxFromSheets([
				{ name: 'Hidden', rows: [[tag]] },
				{ name: 'Tasks', rows: Array.from({ length: 30 }, (_, i) => [tag + i, tag + 'private']) },
			]),
		);
		book.sheets[0].state = 'veryHidden';
		book.sheets[1].columns.push({ min: 1, max: 1, hidden: true });
		book.sheets[1].rowInfo.set(0, { hidden: true });
		return saveXlsx(book);
	}
	const { items, partial } = await compareText('xlsx', await build('S'), await build('T'));
	assert.equal(partial, true);
	assert.equal(items.length, 24);
	assert.ok(items.every((v, i) => v.location === 'Tasks!A' + (i + 2)));
	assert.doesNotMatch(JSON.stringify(items), /private|Hidden/);
});

test('the Word comparison centres a late change and never includes hidden runs', async () => {
	const { createDocument, saveDocx } = await import('ooxml-core/docx');
	async function build(tag) {
		const model = createDocument();
		model.blocks = [
			{
				type: 'paragraph',
				id: 'p',
				runs: [
					{ text: 'A long opening. '.repeat(40) + tag },
					{ text: 'private ' + tag, vanish: true },
				],
			},
		];
		return saveDocx(model);
	}
	const result = await compareText('docx', await build('Before'), await build('After'));
	assert.equal(result.items.length, 1);
	const [item] = result.items;
	assert.equal(item.location, 'Paragraph 1');
	assert.ok(item.before.length < 200);
	assert.match(item.before, /Before$/);
	assert.match(item.after, /After$/);
	assert.doesNotMatch(JSON.stringify(result), /private/);
});

test('PowerPoint groups changes by slide and lists changed notes separately', async () => {
	const { createPresentationFromOutline } = await import('ooxml-core/pptx');
	const deck = (tag) =>
		createPresentationFromOutline([
			{ title: 'Intro' },
			{ title: 'Committed ' + tag, bullets: ['Budget'], notes: 'Check ' + tag },
		]);
	const { items } = await compareText('pptx', await deck('270'), await deck('275'));
	assert.deepEqual(
		items.map((i) => i.location),
		['Slide 2', 'Slide 2 notes'],
	);
	assert.match(items[0].before, /270/);
	assert.match(items[0].after, /275/);
});

test('a chart-only price change appears in comparison without expanding saved text search', async () => {
	const { PptxHandler, chartDataApplySheetEdits } = await import('ooxml-core/pptx');
	const { createStarter } = await import('./starters.js');
	const { previewDocument, searchSavedText } = await import('./content-search-worker.js');
	const before = await createStarter('project-update');
	const handler = new PptxHandler();
	try {
		const { slides } = await handler.load(new Uint8Array(before).buffer);
		const chart = slides[2].elements.find((item) => item.type === 'chart');
		chart.chartData = chartDataApplySheetEdits(chart.chartData, [
			{ kind: 'value', series: 0, category: 0, value: 140 },
		]);
		const after = new Uint8Array(await handler.save(slides));
		assert.deepEqual(await compareText('pptx', before, after), {
			partial: false,
			items: [
				{
					location: 'Slide 3 · Chart 1 · Row 1 · Series 1',
					before: 'Spare parts · Cost (£) · 135',
					after: 'Spare parts · Cost (£) · 140',
				},
			],
		});
		const found = await searchSavedText({ kind: 'pptx', bytes: after, term: '140' });
		assert.equal(found.match, undefined);
		assert.doesNotMatch(JSON.stringify(await previewDocument('pptx', after)), /140/);
	} finally {
		handler.dispose();
	}
});

test('Visio compares a visible caption at the same shape on the same page', async () => {
	const { createVsdx, editVsdx } = await import('ooxml-core/visio');
	const original = await createVsdx();
	const make = async (text) =>
		(
			await editVsdx(original, [
				{
					type: 'create-rectangle',
					shapeId: '2',
					pageId: '0',
					x: 1,
					y: 3,
					width: 2,
					height: 1,
					text,
				},
			])
		).bytes;
	const { items } = await compareText('vsdx', await make('At desk'), await make('On site'));
	assert.equal(items.length, 1);
	assert.match(items[0].location, /Shape 2/);
	assert.equal(items[0].before, 'At desk');
	assert.equal(items[0].after, 'On site');
});

async function deckWithChart(edit) {
	const { PptxHandler } = await import('ooxml-core/pptx');
	const { createStarter } = await import('./starters.js');
	const handler = new PptxHandler();
	try {
		const { slides } = await handler.load(
			new Uint8Array(await createStarter('project-update')).buffer,
		);
		const { elements } = slides[2];
		edit(
			elements.find((item) => item.type === 'chart'),
			elements,
		);
		return new Uint8Array(await handler.save(slides));
	} finally {
		handler.dispose();
	}
}

test('a cleared chart value reads as blank, and a zero stays a zero', async () => {
	const withFirst = (blank) =>
		deckWithChart((chart) => {
			const [series] = chart.chartData.series;
			series.values[0] = 0;
			series.blanks = [blank, false, false];
		});
	const { items } = await compareText('pptx', await withFirst(false), await withFirst(true));
	assert.deepEqual(
		items.map((i) => [i.before, i.after]),
		[['Spare parts · Cost (£) · 0', 'Spare parts · Cost (£) · Blank']],
	);
});

test('a hidden chart is left out of the comparison', async () => {
	const shown = await deckWithChart(() => {});
	const hidden = await deckWithChart((chart) => {
		chart.hidden = true;
	});
	const { items } = await compareText('pptx', shown, hidden);
	assert.ok(items.length > 0);
	assert.ok(
		items.every((i) => i.location.startsWith('Slide 3 · Chart 1') && i.after === undefined),
	);
	assert.deepEqual((await compareText('pptx', hidden, hidden)).items, []);
});

test('a chart larger than the comparison limit is reported as partly checked', async () => {
	const large = await deckWithChart((chart) => {
		// Few values, but the data sheet pads every series to the longest: 150 by 134 cells.
		const { chartData } = chart;
		const categories = Array.from({ length: 134 }, (_, i) => 'Row ' + i);
		chart.chartData = {
			...chartData,
			categories,
			series: Array.from({ length: 150 }, (_, i) => ({
				...chartData.series[0],
				name: 'Series ' + i,
				values: i ? [1] : categories.map((_, row) => row),
			})),
		};
	});
	const result = await compareText('pptx', large, large);
	assert.equal(result.partial, true);
	assert.deepEqual(result.items, []);
});
