import assert from 'node:assert/strict';
import { test } from 'node:test';
import { PptxHandler } from 'ooxml-core/pptx';
import { parseVsdx } from 'ooxml-core/visio';
import { createEditSession, loadXlsx, saveXlsx } from 'ooxml-core/xlsx';
import { searchSavedText } from './content-search-worker.js';
import { createStarter } from './starters.js';
import { workshopFiles } from './workshop-project.js';

test('the workshop opens as five searchable, independent Office documents', async () => {
	assert.equal(workshopFiles.length, 5);
	assert.equal(new Set(workshopFiles.map((file) => file.name)).size, 5);
	for (const file of workshopFiles) {
		const bytes = await file.make();
		const result = await searchSavedText({
			name: file.name,
			kind: file.kind,
			bytes,
			term: 'workshop',
		});
		assert.ok(result.match?.location, file.name);
		assert.equal(file.bytes, undefined);
	}
});

test('the slide shows the committed costs and changing one workbook input updates the balance', async () => {
	const make = (kind) => workshopFiles.find((file) => file.kind === kind).make();
	const book = createEditSession(await loadXlsx(await make('xlsx')));
	const sheet = book.workbook.sheets[0].rows;
	const totals = (rows) => [1, 2, 3].map((col) => rows.get(9).get(col).value);
	assert.deepEqual(totals(sheet), [350, 270, 80]);
	const slides = new PptxHandler();
	try {
		const deck = await slides.load((await make('pptx')).slice().buffer);
		const data = deck.slides[2].elements.find((element) => element.type === 'chart').chartData;
		assert.deepEqual(
			data.series[0].values,
			[3, 4, 5].map((row) => sheet.get(row).get(2).value),
		);
		assert.deepEqual(
			data.categories,
			[3, 4, 5].map((row) => sheet.get(row).get(0).value),
		);
	} finally {
		slides.dispose();
	}
	book.setCellInput(0, 3, 2, '140');
	const updated = await loadXlsx(await saveXlsx(book.workbook));
	assert.deepEqual(totals(updated.sheets[0].rows), [350, 275, 75]);
});

test('the workshop diagram keeps its swimlanes and both ends of every connector', async () => {
	const original = await parseVsdx(await createStarter('cross-functional-flowchart'));
	const [page] = (await parseVsdx(await workshopFiles.find((file) => file.kind === 'vsdx').make()))
		.pages;
	assert.equal(page.name, 'Workshop flow');
	assert.equal(page.connectors.length, 6);
	assert.deepEqual(page.connectors, original.pages[0].connectors);
	const labels = page.shapes.map((shape) => shape.text?.plainText);
	for (const label of [
		'Repair workshop',
		'Visitor',
		'Welcome team',
		'Repair team',
		'Bring item',
		'Check in',
		'Can we fix it?',
		'Repair together',
	])
		assert.ok(labels.includes(label), label);
});
