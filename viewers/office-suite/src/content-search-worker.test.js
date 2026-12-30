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
		match: {
			location: 'Document text',
			excerpt: 'Meeting notes for 成長 [Q3].* <review>',
			target: { type: 'paragraph', paragraphId: 'p0' },
		},
		partial: false,
	});
	assert.equal((await find('Meeting.*')).match, undefined);
});

test('Word can reveal a table paragraph but still returns a footnote without a body target', async () => {
	const { createDocument, saveDocx } = await import('ooxml-core/docx');
	const paragraph = (id, text) => ({ type: 'paragraph', id, runs: [{ text }] });
	const model = createDocument();
	const intro = paragraph('first', 'First');
	intro.runs.push({ text: '', noteReference: { kind: 'footnote', id: '1' } });
	model.blocks = [
		intro,
		{ type: 'table', id: 'table', rows: [[{ paragraphs: [paragraph('cell', 'Cell text')] }]] },
	];
	model.footnotes = [{ id: '1', blocks: [paragraph('note', 'Footnote text')] }];
	const find = reader('docx', await saveDocx(model));
	assert.deepEqual((await find('cell')).match.target, {
		type: 'paragraph',
		paragraphId: 't1-r0c0p0',
	});
	assert.deepEqual((await find('footnote')).match, {
		location: 'Document text',
		excerpt: 'Footnote text',
	});
});

test('Excel keeps the original sheet index while omitting hidden sheets, rows and columns', async () => {
	const { createXlsxFromSheets } = await import('ooxml-core/automation');
	const { loadXlsx, saveXlsx } = await import('ooxml-core/xlsx');
	const book = await loadXlsx(
		await createXlsxFromSheets([
			{ name: 'Private sheet', rows: [['private cell']] },
			{ name: 'Budget', rows: [['(Q1).*', 42, '=SUM(B1:B1)', 'private column'], ['private row']] },
		]),
	);
	book.sheets[0].state = 'veryHidden';
	book.sheets[1].rowInfo.set(1, { hidden: true });
	book.sheets[1].columns.push({ min: 3, max: 3, hidden: true });
	const find = reader('xlsx', await saveXlsx(book));
	for (const [term, address, excerpt] of [
		['(q1).*', 'A1', '(Q1).*'],
		['42', 'B1', '42'],
		['sum(', 'C1', '=SUM(B1:B1)'],
	]) {
		assert.deepEqual((await find(term)).match, {
			location: 'Budget!' + address,
			excerpt,
			target: { type: 'cells', sheetIndex: 1, cells: [{ address }] },
		});
	}
	assert.deepEqual((await find('budget')).match, {
		location: 'Sheet name',
		excerpt: 'Budget',
		target: { type: 'sheet', sheetIndex: 1 },
	});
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
			target: { type: 'slide', slideIndex: 1 },
		});
		assert.deepEqual((await find('charts')).match, {
			location: 'Slide 2 notes',
			excerpt: 'Bring the charts',
			target: { type: 'slide', slideIndex: 1 },
		});
		assert.equal((await find('hidden target')).match, undefined);
	} finally {
		handler.dispose();
	}
});

test('PowerPoint keeps the real position but omits an ambiguous jump after a missing part', async () => {
	const { createPresentationFromOutline } = await import('ooxml-core/pptx');
	const { indexZipArchive, writeZipIncremental } = await import('ooxml-core/opc');
	const bytes = await createPresentationFromOutline([
		{ title: 'First' },
		{ title: 'Second slide' },
	]);
	const damaged = await writeZipIncremental(
		indexZipArchive(bytes),
		new Map(),
		new Set(['ppt/slides/slide1.xml']),
	);
	assert.deepEqual(await reader('pptx', damaged)('second'), {
		match: { location: 'Slide 2', excerpt: 'Second slide' },
		partial: true,
	});
});

test('Visio returns page and shape IDs with an excerpt beyond the normal shape preview', async () => {
	const { createVsdx, editVsdx } = await import('ooxml-core/visio');
	const pages = await editVsdx(await createVsdx(), [
		{ type: 'insert-page', pageId: '37', afterPageId: '0', name: 'Review' },
	]);
	const { bytes } = await editVsdx(pages.bytes, [
		{
			type: 'create-rectangle',
			pageId: '37',
			shapeId: '18',
			x: 2,
			y: 3,
			width: 2,
			height: 1,
			text: 'a'.repeat(200) + 'Check quality' + 'z'.repeat(100),
		},
	]);
	const result = await reader('vsdx', bytes)('quality');
	assert.equal(result.partial, false);
	assert.equal(result.match.location, 'Review');
	assert.deepEqual(result.match.target, { type: 'shape_text', pageId: '37', shapeId: '18' });
	assert.match(result.match.excerpt, /^…a+Check qualityz+…$/u);
	assert.ok(result.match.excerpt.length <= 89);
});

test('unsupported files, invalid queries and unreadable packages fail without an excerpt', async () => {
	const bytes = Uint8Array.of(1, 2, 3);
	await assert.rejects(reader('unknown', bytes)('test'), /Unsupported/);
	await assert.rejects(reader('docx', bytes)('a'.repeat(257)), /Invalid search/);
	await assert.rejects(reader('xlsx', bytes)('test'));
});
