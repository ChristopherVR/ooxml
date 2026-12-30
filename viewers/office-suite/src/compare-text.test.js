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
