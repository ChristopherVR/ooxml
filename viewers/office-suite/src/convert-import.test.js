import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { loadDocx } from 'ooxml-core/docx';
import { writeZipIncrementalSync } from 'ooxml-core/opc';
import { PptxHandler, createArrayBufferCopy } from 'ooxml-core/pptx';
import { loadWorkbook } from 'ooxml-core/xlsx/load';
import { buildPdf, simplePdf } from '../../../src/core/pdf/test-support/build.ts';
import { ODF } from '../../../src/core/xml/odf.ts';
import { canConvertImport, importExtensions } from './convert-import-types.js';
import { convertImport } from './convert-import.js';
import { pageNotes } from './pdf-review.js';

const fixture = (path) => readFile(new URL(`../../../${path}`, import.meta.url));
const text = (value) => new TextEncoder().encode(value);
const accept = () => true;
const refusePrompt = () => assert.fail('Invalid inputs must never offer to import a copy.');

/** A minimal ODF package with an uncompressed mimetype first, or the flat XML equivalent. */
function openDocument(kind, body, flat = false) {
	const namespaces = ['office', 'draw', 'svg', 'text', 'table']
		.map((name) => `xmlns:${name}="${ODF[name]}"`)
		.join(' ');
	const mime = 'application/vnd.oasis.opendocument.' + kind;
	const tag = flat ? 'office:document' : 'office:document-content';
	const content = `<${tag} ${namespaces} office:mimetype="${mime}"><office:body>${body}</office:body></${tag}>`;
	if (flat) return text(content);
	return writeZipIncrementalSync(
		null,
		new Map([
			['mimetype', mime],
			['content.xml', content],
		]),
		new Set(),
		{ level: 0 },
	);
}

test('picker conversion does not intercept native files or the existing Excel binary importer', () => {
	for (const extension of importExtensions)
		assert.ok(canConvertImport('Report' + extension.toUpperCase()));
	for (const name of [
		'doc',
		'Book.docx',
		'Book.xls',
		'Book.xlsb',
		'Book.xla',
		'Book.pptm',
		'Book.doc.bak',
	])
		assert.equal(canConvertImport(name), false, name);
});

test('DOC creates a separate Word package with an editable table and conversion warnings', async () => {
	const bytes = await fixture(
		'src/core/docx/load/__fixtures__/legacy-doc/structure-table-simple.doc',
	);
	const original = Buffer.from(bytes);
	const name = 'Quarter.1.DOC';
	const result = await convertImport(name, bytes, (from, to, warnings, app) => {
		assert.deepEqual([from, to, app], [name, 'Quarter.1.docx', 'Word']);
		assert.match(warnings.join(' '), /Revision marks.*macros/u);
		return true;
	});
	assert.equal(result.name, 'Quarter.1.docx');
	const { model } = await loadDocx(result.bytes);
	assert.equal(model.blocks[1].rows[0][0].paragraphs[0].runs[0].text, 'R1C1');
	assert.deepEqual(bytes, original);
});

test('RTF and OpenDocument text reopen as editable Word paragraphs', async () => {
	const body = '<office:text><text:p>Plan</text:p></office:text>';
	for (const [ext, bytes] of [
		['rtf', text(String.raw`{\rtf1\ansi Plan}`)],
		['odt', openDocument('text', body)],
		['ott', openDocument('text-template', body)],
		['fodt', openDocument('text', body, true)],
	]) {
		const copy = await convertImport('Project.' + ext, bytes, accept);
		assert.equal(copy.name, 'Project.docx');
		assert.equal((await loadDocx(copy.bytes)).model.blocks[0].runs[0].text, 'Plan');
	}
});

test('PDF becomes a Word copy with a layout warning, never a truncated extract', async () => {
	const bytes = await fixture('src/core/docx/pdf-import/__fixtures__/bold-line-in-paragraph.pdf');
	const copy = await convertImport('Article.pdf', bytes, accept);
	assert.equal(copy.name, 'Article.docx');
	assert.match(copy.warnings.join(' '), /converted from a PDF/u);
	assert.equal((await loadDocx(copy.bytes)).model.blocks[0].runs[0].text, 'Heading');
	const pages = Array.from({ length: 251 }, () => '<< /Type /Page /Parent 2 0 R >>');
	const ids = pages.map((_, i) => `${i + 3} 0 R`).join(' ');
	const oversized = buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		`<< /Type /Pages /Count 251 /Kids [${ids}] /MediaBox [0 0 500 800] >>`,
		...pages,
	]);
	await assert.rejects(convertImport('Manual.pdf', oversized, refusePrompt), /250 pages/u);
});

test('the confirmation identifies scanned pages and previews exactly the proposed Word bytes', async () => {
	const image =
		'<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceGray /BitsPerComponent 8 /Length 4 >>\nstream\n\u0000\u00ff\u00ff\u0000\nendstream';
	const pdf = simplePdf('q 612 0 0 792 0 0 cm /Im Do Q', {
		resources: '/XObject << /Im 6 0 R >>',
		objects: [image],
	});
	let preview;
	const copy = await convertImport(
		'Scan.pdf',
		pdf,
		async (name, target, warnings, app, getBytes) => {
			assert.match(
				warnings.join(' '),
				/page 1\. Scanned pages without a text layer stay as pictures/u,
			);
			preview = await getBytes();
			return true;
		},
	);
	assert.equal(copy.bytes, preview);
	assert.equal(copy.name, 'Scan.docx');
});

test('CSV and TSV preserve identifiers, quoted newlines and literal formulas', async () => {
	for (const [ext, delimiter] of [
		['csv', ','],
		['csv', ';'],
		['tsv', '\t'],
	]) {
		const row = ['0017', '123456789012345678', '31.5', '=1+2', '"Two\nlines"', '+SUM(B2:B3)'];
		const input = text(row.join(delimiter));
		const copy = await convertImport('Sales.' + ext, input, accept);
		assert.equal(copy.name, 'Sales.xlsx');
		assert.match(copy.warnings.join(' '), /Formulas stay as text/u);
		const workbook = await loadWorkbook(copy.bytes);
		const cells = Array.from(workbook.sheets[0].rows.get(0).values());
		assert.deepEqual(
			cells.map(({ value }) => value),
			['0017', '123456789012345678', 31.5, '=1+2', 'Two\nlines', '+SUM(B2:B3)'],
		);
		assert.ok(cells.every((cell) => cell.formula === undefined));
	}
});

test('oversized CSV and TSV fail before confirmation', async () => {
	for (const [ext, bytes, reason] of [
		['csv', new Uint8Array(4 * 1024 * 1024 + 1).fill(65), /4 MB/u],
		['csv', text('A'.repeat(32768)), /too long/u],
		['csv', text(('A,'.repeat(99) + 'A\n').repeat(2501)), /250,000 fields/u],
		['tsv', text('A\t'.repeat(16384)), /16,384 columns/u],
		['tsv', text('A\n'.repeat(100001)), /100,000 rows/u],
	])
		await assert.rejects(convertImport('Data.' + ext, bytes, refusePrompt), reason);
});

test('OpenDocument spreadsheets keep live cell formulas in the XLSX copy', async () => {
	const body = `<office:spreadsheet><table:table table:name="Budget"><table:table-row>
		<table:table-cell office:value-type="float" office:value="42"/>
		<table:table-cell table:formula="of:=[.A1]+1" office:value-type="float" office:value="43"/>
		</table:table-row></table:table></office:spreadsheet>`;
	for (const ext of ['ods', 'ots', 'fods']) {
		const kind = ext === 'ots' ? 'spreadsheet-template' : 'spreadsheet';
		const copy = await convertImport('Q2.' + ext, openDocument(kind, body, ext === 'fods'), accept);
		assert.equal(copy.name, 'Q2.xlsx');
		const sheet = (await loadWorkbook(copy.bytes)).sheets[0];
		assert.equal(sheet.name, 'Budget');
		assert.equal(sheet.rows.get(0).get(1).formula, 'A1+1');
	}
});

test('legacy PowerPoint and simple text-frame OpenDocument decks reopen as PPTX', async () => {
	const bytes = await fixture('e2e/pptx/fixtures/sample-deck.ppt');
	const frame = `<draw:frame svg:width="8cm" svg:height="2cm" svg:x="1cm" svg:y="1cm">
		<draw:text-box><text:p>Opening</text:p></draw:text-box></draw:frame>`;
	const odp = (element) =>
		openDocument(
			'presentation',
			`<office:presentation><draw:page draw:name="Cover">${element}</draw:page></office:presentation>`,
		);
	const handler = new PptxHandler();
	try {
		const deck = await convertImport('Deck.ppt', bytes, accept);
		assert.equal(deck.name, 'Deck.pptx');
		assert.equal((await handler.load(createArrayBufferCopy(deck.bytes))).slides.length, 7);
		const copy = await convertImport('Title.odp', odp(frame), accept);
		assert.match(copy.warnings.join(' '), /Only slide text frames/u);
		const slides = (await handler.load(createArrayBufferCopy(copy.bytes))).slides;
		assert.equal(slides[0].elements[0].text, 'Opening');
		await assert.rejects(
			convertImport('Mixed.odp', odp('<draw:rect/>'), refusePrompt),
			/simple text frames/u,
		);
		await assert.rejects(convertImport('Fake.odp', deck.bytes, refusePrompt), /extension/u);
		await assert.rejects(convertImport('Fake.ppt', deck.bytes, refusePrompt), /extension/u);
	} finally {
		handler.dispose();
	}
});

test('cancelling returns no copy and a mismatched extension never reaches the prompt', async () => {
	let prompted = 0;
	const result = await convertImport('Book.tsv', text('Code\tCost\nA1\t2'), async (...args) => {
		assert.equal(args[3], 'Excel');
		prompted++;
		return false;
	});
	assert.equal(result, undefined);
	assert.equal(prompted, 1);
	await assert.rejects(
		convertImport('Wrong.doc', text(String.raw`{\rtf1\ansi Private}`), refusePrompt),
		/extension/u,
	);
	await assert.rejects(convertImport('Wrong.ods', text('A,B,C'), refusePrompt), /extension/u);
	await assert.rejects(convertImport('Wrong.pdf', text('Private'), refusePrompt), /extension/u);
	await assert.rejects(convertImport('Empty.doc', new Uint8Array(), refusePrompt), /non-empty/u);
});

test('protected presentations never offer a copy without protection', async () => {
	const bytes = await fixture('src/core/pptx/__tests__/fixtures/encrypted.ppt');
	await assert.rejects(convertImport('Protected.ppt', bytes, refusePrompt), /unprotected file/u);
});

test('PDF page notes preserve late issues and merge only matching notices', () => {
	const pages = Array.from({ length: 15 }, (_, i) => ({ number: i + 1, notes: ['Scan'] }));
	pages[8].notes = ['Missing drawing'];
	pages[14].notes.push('Missing drawing');
	assert.deepEqual(pageNotes(pages), [
		{ label: 'Pages 1–8, 10–15', note: 'Scan' },
		{ label: 'Pages 9, 15', note: 'Missing drawing' },
	]);
});

test('an invalid or cancelled page range cannot replace the last reviewed copy', async () => {
	const bytes = await fixture(
		'src/core/docx/pdf-import/__fixtures__/issue-568-header-picture-2pages.pdf',
	);
	let preview;
	const copy = await convertImport(
		'Budget.pdf',
		bytes,
		async (source, target, warnings, app, getBytes, pages) => {
			assert.equal(pages.count, 2);
			for (const [from, to] of [
				[0, 1],
				[1, 3],
				[2, 1],
				[1.5, 2],
			])
				await assert.rejects(pages.select(from, to), /valid page range/u);
			const full = await getBytes();
			const next = await pages.select(2, 2);
			assert.equal(next.name, 'Budget (page 2).docx');
			assert.equal(next.pdf.from, 2);
			assert.equal(next.pdf.to, 2);
			preview = await getBytes();
			assert.notEqual(preview, full);
			const aborted = new AbortController();
			aborted.abort();
			await assert.rejects(pages.select(1, 2, aborted.signal));
			assert.equal(await getBytes(), preview);
			return true;
		},
	);
	assert.equal(copy.name, 'Budget (page 2).docx');
	assert.equal(preview, copy.bytes);
});
