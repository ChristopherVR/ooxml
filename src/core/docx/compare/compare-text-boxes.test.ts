import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { createDocument, type DocumentModel } from '../model';
import { saveDocx } from '../save';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, texts } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

function fixture(text: string) {
	const model = createDocument();
	model.blocks = [
		{
			type: 'paragraph',
			id: 'outer',
			runs: [
				{ text: 'Label' },
				{
					text: '',
					image: {
						relId: '',
						partName: '',
						contentType: 'application/octet-stream',
						widthPx: 192,
						heightPx: 96,
						textBoxEditable: true,
						textBoxText: [text],
						textBoxContent: { blocks: [{ type: 'paragraph', id: 'story', runs: [{ text }] }] },
					},
				},
			],
		},
	];
	return saveDocx(model);
}

function boxText(model: DocumentModel) {
	const block = model.blocks[0];
	return block?.type === 'paragraph'
		? block.runs.flatMap((run) => texts(run.image?.textBoxContent?.blocks ?? []))
		: [];
}

it('tracks changes inside a uniquely matched text box without replacing the drawing', async () => {
	const result = await compareDocuments(
		await fixture('An old label'),
		await fixture('A new label'),
		COMPARE_OPTIONS,
	);
	expect(result.notCompared).not.toContain('textBoxes');
	const zip = await JSZip.loadAsync(result.bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	expect(xml.match(/<w:drawing[ >]/g)).toHaveLength(1);
	const story = xml.slice(xml.indexOf('<w:txbxContent'), xml.indexOf('</w:txbxContent>'));
	expect(story).toContain('<w:del ');
	expect(story).toContain('<w:ins ');
	expect(listRevisions(result.model)).toHaveLength(2);
	for (const [resolve, text] of [
		[acceptAllRevisions, 'A new label'],
		[rejectAllRevisions, 'An old label'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(boxText(reloaded.model)).toEqual([text]);
		expect(listRevisions(reloaded.model)).toEqual([]);
	}
});

const VML_RECT =
	'<v:rect id="LegacyLabel" style="position:absolute;margin-left:12pt;margin-top:12pt;width:180pt;height:60pt;mso-wrap-style:none" fillcolor="#eef4ff" strokecolor="#224488">';

async function legacyBoxFixture(text: string) {
	const zip = await JSZip.loadAsync(await fixture(text));
	const doc = await zip.file('word/document.xml')!.async('string');
	zip.file(
		'word/document.xml',
		doc.slice(0, doc.indexOf('<w:body>')) +
			'<w:body><w:p><w:r><w:t>Outer label</w:t></w:r><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">' +
			VML_RECT +
			'<v:textbox><w:txbxContent><w:p><w:r><w:t>' +
			text +
			'</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p><w:sectPr/></w:body></w:document>',
	);
	return zip.generateAsync({ type: 'uint8array' });
}

it('serializes nested legacy VML edits without replacing the shape', async () => {
	const result = await compareDocuments(
		await legacyBoxFixture('An old label'),
		await legacyBoxFixture('A new label'),
		COMPARE_OPTIONS,
	);
	expect(result.notCompared).not.toContain('textBoxes');
	expect(listRevisions(result.model)).toHaveLength(2);
	const assertVml = async (bytes: Uint8Array) => {
		const zip = await JSZip.loadAsync(bytes);
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml.match(/<w:pict[ >]/g)).toHaveLength(1);
		expect(xml).not.toContain('<w:drawing');
		expect(xml).toContain(VML_RECT);
		return xml.slice(xml.indexOf('<w:txbxContent'), xml.indexOf('</w:txbxContent>'));
	};
	const compared = await assertVml(result.bytes);
	expect(compared).toContain('<w:ins ');
	expect(compared).toContain('<w:del ');
	for (const [resolve, text] of [
		[acceptAllRevisions, 'A new label'],
		[rejectAllRevisions, 'An old label'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const saved = await loaded.save(resolve(loaded.model));
		const reopened = await loadDocx(saved);
		expect(boxText(reopened.model)).toEqual([text]);
		expect(listRevisions(reopened.model)).toEqual([]);
		expect(await assertVml(saved)).not.toMatch(/<w:(?:ins|del) /);
	}
});

async function tableFixture(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	const start = xml.indexOf('<w:body>') + '<w:body>'.length;
	const end = xml.lastIndexOf('</w:p>', xml.indexOf('<w:sectPr', start));
	const section = xml.indexOf('<w:sectPr', end);
	const table =
		'<w:tbl><w:tblPr><w:tblW w:w="9600" w:type="dxa"/></w:tblPr>' +
		'<w:tblGrid><w:gridCol w:w="4800"/><w:gridCol w:w="4800"/></w:tblGrid><w:tr>' +
		'<w:tc><w:tcPr><w:tcW w:w="4800" w:type="dxa"/></w:tcPr>' +
		xml.slice(start, end + '</w:p>'.length) +
		'</w:tc><w:tc><w:tcPr><w:tcW w:w="4800" w:type="dxa"/></w:tcPr>' +
		'<w:p><w:r><w:t>Unaffected adjacent cell.</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
	zip.file('word/document.xml', xml.slice(0, start) + table + xml.slice(section));
	return zip.generateAsync({ type: 'uint8array' });
}

it.each([
	['DrawingML', fixture],
	['VML', legacyBoxFixture],
] as const)(
	'tracks the %s story inside one paired table cell without revising its table',
	async (_name, make) => {
		const result = await compareDocuments(
			await tableFixture(await make('An old label')),
			await tableFixture(await make('A new label')),
			COMPARE_OPTIONS,
		);
		expect(result.notCompared).not.toContain('textBoxes');
		expect(
			listRevisions(result.model)
				.map(({ kind }) => kind)
				.sort(),
		).toEqual(['delete', 'insert']);
		for (const [resolve, text] of [
			[acceptAllRevisions, 'A new label'],
			[rejectAllRevisions, 'An old label'],
		] as const) {
			const loaded = await loadDocx(result.bytes);
			const reopened = await loadDocx(await loaded.save(resolve(loaded.model)));
			const table = reopened.model.blocks[0];
			expect(table?.type).toBe('table');
			if (table?.type !== 'table') throw new Error('Expected table');
			const cells = table.rows[0]!;
			const images = cells[0]!.paragraphs[0]!.runs.flatMap(({ image }) => (image ? [image] : []));
			expect(images).toHaveLength(1);
			expect(texts(images[0]!.textBoxContent!.blocks)).toEqual([text]);
			expect(texts(cells[1]!.paragraphs)).toEqual(['Unaffected adjacent cell.']);
			expect(listRevisions(reopened.model)).toEqual([]);
		}
	},
);

it('does not guess which repeated table row owns the text box', async () => {
	const duplicateRow = async (value: string) => {
		const zip = await JSZip.loadAsync(await tableFixture(await legacyBoxFixture(value)));
		const xml = await zip.file('word/document.xml')!.async('string');
		const start = xml.indexOf('<w:tr>');
		const end = xml.indexOf('</w:tr>', start) + '</w:tr>'.length;
		const row = xml.slice(start, end);
		zip.file(
			'word/document.xml',
			xml.slice(0, end) +
				row.replace('id="LegacyLabel"', 'id="SecondLegacyLabel"') +
				xml.slice(end),
		);
		return zip.generateAsync({ type: 'uint8array' });
	};
	const result = await compareDocuments(
		await duplicateRow('Old label'),
		await duplicateRow('New label'),
		COMPARE_OPTIONS,
	);
	expect(result.notCompared).toContain('textBoxes');
	expect(listRevisions(result.model)).toEqual([]);
});
