import assert from 'node:assert/strict';
import test from 'node:test';
import { searchSavedText } from './content-search-worker.js';

const reader = (kind, bytes) => (term) => searchSavedText({ kind, bytes, term });

test('Word finds literal multilingual text across styled runs with its original casing', async () => {
	const { createDocument, saveDocx } = await import('ooxml-core/docx');
	const model = createDocument();
	model.blocks = [
		{
			type: 'paragraph',
			id: 'p0',
			runs: [
				{ text: 'Meeting notes for ' },
				{ text: '成長', bold: true },
				{ text: ' [Q3].* <review>' },
			],
		},
	];
	const find = reader('docx', await saveDocx(model));
	assert.deepEqual(await find('成長 [q3].*'), {
		match: { location: 'Document text', excerpt: 'Meeting notes for 成長 [Q3].* <review>' },
		partial: false,
	});
	assert.equal((await find('Meeting.*')).match, undefined);
});

test('Excel labels visible matches and omits hidden sheets, rows and columns', async () => {
	const { createXlsxFromSheets } = await import('ooxml-core/automation');
	const { loadXlsx, saveXlsx } = await import('ooxml-core/xlsx');
	const book = await loadXlsx(
		await createXlsxFromSheets([
			{ name: 'Budget', rows: [['(Q1).*', 42, '=SUM(B1:B1)', 'private column'], ['private row']] },
			{ name: 'Private sheet', rows: [['private cell']] },
		]),
	);
	book.sheets[1].state = 'veryHidden';
	book.sheets[0].rowInfo.set(1, { hidden: true });
	book.sheets[0].columns.push({ min: 3, max: 3, hidden: true });
	const find = reader('xlsx', await saveXlsx(book));
	assert.deepEqual((await find('(q1).*')).match, { location: 'Budget!A1', excerpt: '(Q1).*' });
	assert.deepEqual((await find('42')).match, { location: 'Budget!B1', excerpt: '42' });
	assert.deepEqual((await find('sum(')).match, { location: 'Budget!C1', excerpt: '=SUM(B1:B1)' });
	assert.deepEqual((await find('budget')).match, { location: 'Sheet name', excerpt: 'Budget' });
	assert.equal((await find('private')).match, undefined);
});

test('a workbook larger than the visible cell budget reports its partial read', async () => {
	const { createXlsxFromSheets } = await import('ooxml-core/automation');
	const rows = Array.from({ length: 200 }, () => Array(100).fill(1));
	rows.push(['beyond budget']);
	const find = reader('xlsx', await createXlsxFromSheets([{ name: 'Test', rows }]));
	const result = await find('beyond');
	assert.equal(result.partial, true);
	assert.equal(result.match, undefined);
});

test('PowerPoint returns the matching slide or its speaker notes, ignoring hidden slides', async () => {
	const { createPresentationFromOutline, PptxHandler } = await import('ooxml-core/pptx');
	const bytes = await createPresentationFromOutline([
		{ title: 'Hidden target' },
		{ title: 'Field research', bullets: ['Spring forecast'], notes: 'Bring the charts' },
	]);
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(bytes).buffer);
		data.slides[0].hidden = true;
		const find = reader('pptx', new Uint8Array(await handler.save(data.slides)));
		assert.deepEqual((await find('field')).match, {
			location: 'Slide 2',
			excerpt: 'Field research',
		});
		assert.deepEqual((await find('charts')).match, {
			location: 'Slide 2 notes',
			excerpt: 'Bring the charts',
		});
		assert.equal((await find('hidden target')).match, undefined);
	} finally {
		handler.dispose();
	}
});

test('Visio centres an excerpt on a match beyond the normal shape preview', async () => {
	const { createVsdx, editVsdx } = await import('ooxml-core/visio');
	const { bytes } = await editVsdx(await createVsdx(), [
		{
			type: 'create-rectangle',
			pageId: '0',
			shapeId: '1',
			x: 2,
			y: 3,
			width: 2,
			height: 1,
			text: 'a'.repeat(200) + 'Check quality' + 'z'.repeat(100),
		},
	]);
	const result = await reader('vsdx', bytes)('quality');
	assert.equal(result.partial, false);
	assert.equal(result.match.location, 'Page-1');
	assert.match(result.match.excerpt, /^…a+Check qualityz+…$/u);
	assert.ok(result.match.excerpt.length <= 89);
});

test('unsupported files, invalid queries and unreadable packages fail without an excerpt', async () => {
	const bytes = Uint8Array.of(1, 2, 3);
	await assert.rejects(reader('unknown', bytes)('test'), /Unsupported/);
	await assert.rejects(reader('docx', bytes)('a'.repeat(257)), /Invalid search/);
	await assert.rejects(reader('xlsx', bytes)('test'));
});
