import assert from 'node:assert/strict';
import test from 'node:test';
import { previewDocument, searchSavedText } from './content-search-worker.js';

const reader = (kind, bytes) => (term) => searchSavedText({ kind, bytes, term });

// Add saved states the normal writers do not produce, such as an uncached formula.
async function replacePartText(bytes, path, from, to) {
	const { indexZipArchive, inflateZipEntry, writeZipIncremental } = await import('ooxml-core/opc');
	const zip = indexZipArchive(bytes);
	const text = new TextDecoder().decode(await inflateZipEntry(zip.entries.get(path)));
	assert.ok(text.includes(from));
	return writeZipIncremental(zip, new Map([[path, text.replace(from, to)]]));
}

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
	const bytes = await saveDocx(model);
	const find = reader('docx', bytes);
	assert.deepEqual((await find('cell')).match.target, {
		type: 'paragraph',
		paragraphId: 't1-r0c0p0',
	});
	assert.deepEqual((await find('footnote')).match, {
		location: 'Document text',
		excerpt: 'Footnote text',
	});
	assert.deepEqual(await previewDocument('docx', bytes), {
		items: [
			{
				location: 'Paragraph 1',
				excerpt: 'First',
				target: { type: 'paragraph', paragraphId: 'p0' },
			},
			{
				location: 'Table 1 · Row 1',
				excerpt: 'Cell text',
				target: { type: 'paragraph', paragraphId: 't1-r0c0p0' },
			},
		],
		partial: false,
	});
});

test('Word search and preview omit hidden runs even next to a match', async () => {
	const { createDocument, saveDocx } = await import('ooxml-core/docx');
	const model = createDocument();
	model.characterStyles.styles.Hidden = {
		id: 'Hidden',
		name: 'Hidden',
		type: 'character',
		formatting: { vanish: true },
	};
	model.blocks = [
		{
			type: 'paragraph',
			id: 'p0',
			runs: [
				{ text: '  计划   ' },
				{ text: 'private', vanish: true },
				{ text: 'deleted', revision: { kind: 'delete', id: '1', author: 'Editor' } },
				{ text: '<Q4>', bold: true },
				{ text: 'confidential', style: 'Hidden' },
			],
		},
		{ type: 'paragraph', id: 'p1', runs: [{ text: 'a'.repeat(158) + '👩‍💻 team' }] },
	];
	const bytes = await saveDocx(model);
	const find = reader('docx', bytes);
	for (const term of ['private', 'confidential', 'deleted']) {
		assert.equal((await find(term)).match, undefined);
	}
	assert.equal((await find('Q4')).match.excerpt, '  计划   <Q4>');
	assert.equal((await find('计划   <Q4>')).match.target.paragraphId, 'p0');
	const { items, partial } = await previewDocument('docx', bytes);
	assert.deepEqual(
		items.map((item) => item.excerpt),
		['计划 <Q4>', 'a'.repeat(158) + '…'],
	);
	assert.equal(partial, true);
});

test('a saved document keeps text boxes and headers searchable without body jumps', async () => {
	const { createDocument, saveDocx, sectionsOf } = await import('ooxml-core/docx');
	const model = createDocument();
	const story = (text) => ({
		blocks: [{ type: 'paragraph', id: text, runs: [{ text }] }],
	});
	model.blocks[0].runs.push({
		text: '',
		image: {
			relId: '',
			partName: '',
			contentType: 'application/octet-stream',
			widthPx: 192,
			heightPx: 96,
			textBoxEditable: true,
			textBoxText: ['Box caption'],
			textBoxContent: story('Box caption'),
		},
	});
	model.sections = [{ ...sectionsOf(model)[0], headers: { default: story('Page caption') } }];
	const find = reader('docx', await saveDocx(model));
	const { passages } = await find('caption');
	assert.deepEqual(
		passages.items.map((item) => item.excerpt),
		['Box caption', 'Page caption'],
	);
	assert.ok(passages.items.every((item) => !item.target));
});

test('neither the saved overview nor search reveals deleted table rows and cells', async () => {
	const { createDocument, saveDocx } = await import('ooxml-core/docx');
	const model = createDocument();
	const cell = (text) => ({
		paragraphs: [{ type: 'paragraph', id: text, runs: [{ text }] }],
	});
	model.blocks = [
		{
			type: 'table',
			id: 't0',
			rows: [
				[cell('Removed row')],
				[{ ...cell('Removed cell'), cellRevision: { kind: 'cellDelete', author: 'A', id: '5' } }],
				[cell('Visible cell')],
			],
			rowProperties: [{ revision: { kind: 'delete', author: 'A', id: '4' } }, {}, {}],
		},
	];
	const bytes = await saveDocx(model);
	const find = reader('docx', bytes);
	assert.equal((await find('Removed')).match, undefined);
	assert.equal((await find('Visible')).match.target.paragraphId, 't0-r2c0p0');
	const { items } = await previewDocument('docx', bytes);
	assert.deepEqual(
		items.map((item) => item.excerpt),
		['Visible cell'],
	);
});

test('a preview stops after twelve nonempty lines and flags only an actual omission', async () => {
	const { createDocx } = await import('ooxml-core/automation');
	const lines = Array.from({ length: 12 }, (_, index) => 'Line ' + (index + 1));
	const exact = await previewDocument('docx', await createDocx([' ', ...lines, '']));
	assert.equal(exact.partial, false);
	assert.deepEqual(
		exact.items.map(({ excerpt }) => excerpt),
		lines,
	);
	const clipped = await previewDocument('docx', await createDocx([' ', ...lines, 'More']));
	assert.deepEqual(clipped, { ...exact, partial: true });
});

test('Excel keeps the original sheet index while omitting hidden sheets, rows and columns', async () => {
	const { createXlsxFromSheets } = await import('ooxml-core/automation');
	const { loadXlsx, saveXlsx } = await import('ooxml-core/xlsx');
	const book = await loadXlsx(
		await createXlsxFromSheets([
			{ name: 'Private sheet', rows: [['private cell']] },
			{
				name: 'Budget',
				rows: [
					['(Q1).*', 42, '=SUM(B1:B1)', 'private column'],
					['private row'],
					['', false, 0],
					[0.1 + 0.2],
				],
			},
		]),
	);
	book.sheets[0].state = 'veryHidden';
	book.sheets[1].rowInfo.set(1, { hidden: true });
	book.sheets[1].columns.push({ min: 3, max: 3, hidden: true });
	const bytes = await saveXlsx(book);
	const find = reader('xlsx', bytes);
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
	const unrounded = await replacePartText(
		bytes,
		'xl/worksheets/sheet2.xml',
		'<v>42</v>',
		'<v>0.7999999999999999</v>',
	);
	const numeric = reader('xlsx', unrounded);
	assert.equal((await numeric('0.8')).match.excerpt, '0.8');
	assert.equal((await numeric('0.79999')).match, undefined);
	assert.match((await previewDocument('xlsx', unrounded)).items[0].excerpt, /0\.8/u);
	const uncached = await replacePartText(
		bytes,
		'xl/worksheets/sheet2.xml',
		'</f><v>42</v>',
		'</f>',
	);
	assert.deepEqual(await previewDocument('xlsx', uncached), {
		items: [
			{
				location: 'Budget!A1:C1',
				excerpt: '(Q1).* · 42 · =SUM(B1:B1)',
				target: { type: 'cells', sheetIndex: 1, cells: [{ address: 'A1' }] },
			},
			{
				location: 'Budget!B3:C3',
				excerpt: 'false · 0',
				target: { type: 'cells', sheetIndex: 1, cells: [{ address: 'B3' }] },
			},
			{
				location: 'Budget!A4',
				excerpt: '0.3',
				target: { type: 'cells', sheetIndex: 1, cells: [{ address: 'A4' }] },
			},
		],
		partial: false,
	});
});

test('search returns distinct paragraphs and clips long excerpts without orphan surrogate halves', async () => {
	const { createDocument, saveDocx } = await import('ooxml-core/docx');
	const model = createDocument();
	model.blocks = ['target target', '🐟' + 'a'.repeat(39) + 'TARGET' + 'b'.repeat(39) + '🐟'].map(
		(text, i) => ({
			type: 'paragraph',
			id: 'p' + i,
			runs: [{ text }],
		}),
	);
	const { passages } = await reader('docx', await saveDocx(model))('target');
	assert.equal(passages.items.length, 2);
	assert.equal(passages.partial, false);
	assert.equal(passages.items[1].excerpt, '…' + 'a'.repeat(39) + 'TARGET' + 'b'.repeat(39) + '…');
	assert.deepEqual(passages.items[1].target, { type: 'paragraph', paragraphId: 'p1' });
});

test('large result sets give at most twelve locations and distinguish an actual omission', async () => {
	const { createXlsxFromSheets } = await import('ooxml-core/automation');
	const rows = Array.from({ length: 13 }, (_, i) => [i === 12 ? 'match' : 'match here']);
	const find = reader('xlsx', await createXlsxFromSheets([{ name: 'Test', rows }]));
	const first = await find('match');
	const full = await find('here');
	for (const result of [first, full]) {
		assert.equal(result.passages.items.length, 12);
		assert.deepEqual(result.passages.items[0], result.match);
		assert.equal(result.passages.items[11].location, 'Test!A12');
		assert.equal(result.partial, false);
	}
	assert.equal(first.passages.partial, true);
	assert.equal(full.passages.partial, false);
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
		{ title: 'Hidden shape', bullets: ['Check dates', 'Arrange venue'] },
	]);
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(bytes).buffer);
		data.slides[0].hidden = true;
		data.slides[2].elements.find(({ text }) => text === 'Hidden shape').hidden = true;
		const saved = new Uint8Array(await handler.save(data.slides));
		const find = reader('pptx', saved);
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
		assert.deepEqual(await previewDocument('pptx', saved), {
			items: [
				{
					location: 'Slide 2',
					excerpt: 'Field research',
					target: { type: 'slide', slideIndex: 1 },
				},
				{
					location: 'Slide 3',
					excerpt: '• Check dates',
					target: { type: 'slide', slideIndex: 2 },
				},
			],
			partial: false,
		});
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
	const match = { location: 'Slide 2', excerpt: 'Second slide' };
	assert.deepEqual(await reader('pptx', damaged)('second'), {
		match,
		passages: { items: [match], partial: true },
		partial: true,
	});
	assert.deepEqual(await previewDocument('pptx', damaged), {
		items: [{ location: 'Slide 2', excerpt: 'Second slide' }],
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

test('the Visio preview omits hidden text and preserves the visible shape target', async () => {
	const { createVsdx, editVsdx } = await import('ooxml-core/visio');
	const base = { type: 'create-rectangle', pageId: '0', y: 3, width: 2, height: 1 };
	const { bytes } = await editVsdx(await createVsdx(), [
		{ ...base, shapeId: '2', x: 1, text: 'Hidden caption' },
		{ ...base, shapeId: '3', x: 4, text: 'Sign off' },
	]);
	const hidden = await replacePartText(
		bytes,
		'visio/pages/page1.xml',
		'<Cell N="PinX"',
		'<Cell N="HideText" V="1"/><Cell N="PinX"',
	);
	assert.equal((await reader('vsdx', hidden)('Hidden caption')).match, undefined);
	assert.deepEqual(await previewDocument('vsdx', hidden), {
		items: [
			{
				location: 'Page-1',
				excerpt: 'Sign off',
				target: { type: 'shape_text', pageId: '0', shapeId: '3' },
			},
		],
		partial: false,
	});
});

test('unsupported files, invalid queries and unreadable packages fail without an excerpt', async () => {
	const bytes = Uint8Array.of(1, 2, 3);
	await assert.rejects(reader('unknown', bytes)('test'), /Unsupported/);
	await assert.rejects(reader('docx', bytes)('a'.repeat(257)), /Invalid search/);
	await assert.rejects(reader('xlsx', bytes)('test'));
	await assert.rejects(previewDocument('unknown', bytes), /Unsupported/);
	await assert.rejects(previewDocument('docx', bytes));
});
