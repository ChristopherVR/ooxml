import { twips } from '../index';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { createDocument, type DocumentModel } from '../model';
import { saveDocx } from '../save';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, texts } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

function boxParagraph(text: string, id = 'outer'): DocumentModel['blocks'][number] {
	return {
		type: 'paragraph',
		id,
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
					textBoxContent: { blocks: [{ type: 'paragraph', id: id + '-story', runs: [{ text }] }] },
				},
			},
		],
	};
}

function fixture(text: string) {
	const model = createDocument();
	model.blocks = [boxParagraph(text)];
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

it('replaces the text boxes of repeated table rows whole', async () => {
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
	// Neither box is compared in place: each is replaced whole, so both directions are exact.
	expect(result.notCompared).not.toContain('textBoxes');
	expect(listRevisions(result.model).map((revision) => revision.kind)).toEqual([
		'delete',
		'insert',
		'delete',
		'insert',
	]);
	for (const [resolve, label] of [
		[acceptAllRevisions, 'New label'],
		[rejectAllRevisions, 'Old label'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const xml = await (
			await JSZip.loadAsync(await loaded.save(resolve(loaded.model)))
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml.match(/<w:t>(Old|New) label<\/w:t>/g)).toEqual([
			`<w:t>${label}</w:t>`,
			`<w:t>${label}</w:t>`,
		]);
	}
});

async function withStoryTextBoxes(text: string, differingFallback = false) {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'body', runs: [{ text: 'Unaffected main body' }] }];
	model.sections = [
		{
			endsAtBlockId: 'body',
			type: 'nextPage',
			pageWidthTwips: twips(12240),
			pageHeightTwips: twips(15840),
			orientation: 'portrait',
			marginTopTwips: twips(1440),
			marginRightTwips: twips(1440),
			marginBottomTwips: twips(1440),
			marginLeftTwips: twips(1440),
			columns: { count: 1, equalWidth: true },
			headers: {
				default: {
					partName: 'word/header1.xml',
					blocks: [boxParagraph(text + ' header', 'header')],
				},
			},
			footers: {
				default: {
					partName: 'word/footer1.xml',
					blocks: [boxParagraph(text + ' footer', 'footer')],
				},
			},
		},
	];
	const zip = await JSZip.loadAsync(await saveDocx(model));
	for (const partName of ['word/header1.xml', 'word/footer1.xml']) {
		const xml = await zip.file(partName)!.async('string');
		const drawing = xml.match(/<w:drawing[ >][\s\S]*?<\/w:drawing>/)?.[0];
		const story = drawing?.match(/<w:txbxContent[ >][\s\S]*?<\/w:txbxContent>/)?.[0];
		if (!drawing || !story) throw new Error('Expected a native textbox story');
		const fallbackStory = differingFallback ? story.replace(text, 'Different fallback') : story;
		const compatibility =
			'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
			'<mc:Choice Requires="wps" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
			drawing +
			'</mc:Choice><mc:Fallback><w:pict xmlns:v="urn:schemas-microsoft-com:vml">' +
			VML_RECT +
			'<v:textbox>' +
			fallbackStory +
			'</v:textbox></v:rect></w:pict></mc:Fallback></mc:AlternateContent>';
		zip.file(partName, xml.replace(drawing, compatibility));
	}
	return zip.generateAsync({ type: 'uint8array' });
}

it('tracks text in one existing header and footer drawing without revising its anchor', async () => {
	const result = await compareDocuments(
		await withStoryTextBoxes('An old'),
		await withStoryTextBoxes('A new'),
		COMPARE_OPTIONS,
	);
	expect(result.notCompared).not.toContain('textBoxes');
	expect(listRevisions(result.model).map((rev) => rev.kind)).toEqual([
		'delete',
		'insert',
		'delete',
		'insert',
	]);
	const stories = (model: DocumentModel) => {
		const section = model.sections?.[0];
		return [section?.headers?.default, section?.footers?.default];
	};
	const archive = await JSZip.loadAsync(result.bytes);
	for (const story of stories(result.model)) {
		const xml = await archive.file(story!.partName!)!.async('string');
		expect(xml.match(/<w:drawing[ >]/g)).toHaveLength(1);
		expect(xml.match(/<v:rect[ >]/g)).toHaveLength(1);
		expect(xml.match(/<w:txbxContent[ >]/g)).toHaveLength(2);
		expect(xml.match(/<w:del /g)).toHaveLength(2);
		expect(xml.match(/<w:ins /g)).toHaveLength(2);
		const outer = xml.slice(0, xml.indexOf('<w:txbxContent'));
		expect(outer).not.toMatch(/<w:(ins|del) /);
		const inner = xml.slice(xml.indexOf('<w:txbxContent'), xml.indexOf('</w:txbxContent>'));
		expect(inner).toMatch(/<w:del /);
		expect(inner).toMatch(/<w:ins /);
	}
	for (const [resolve, expected] of [
		[acceptAllRevisions, 'A new'],
		[rejectAllRevisions, 'An old'],
	] as const) {
		const base = await loadDocx(result.bytes);
		const resolved = await base.save(resolve(base.model));
		const resolvedZip = await JSZip.loadAsync(resolved);
		const reopened = await loadDocx(resolved);
		expect(texts(reopened.model.blocks)).toEqual(['Unaffected main body']);
		for (const [index, story] of stories(reopened.model).entries()) {
			const block = story?.blocks[0];
			if (block?.type !== 'paragraph' || !story?.partName)
				throw new Error('Expected the reopened textbox anchor');
			const xml = await resolvedZip.file(story.partName)!.async('string');
			const branches = xml.match(/<w:txbxContent[ >][\s\S]*?<\/w:txbxContent>/g);
			expect(branches).toHaveLength(2);
			expect(branches?.[0]).toBe(branches?.[1]);
			const images = block.runs.flatMap((run) => (run.image ? [run.image] : []));
			expect(images).toHaveLength(1);
			expect(texts(images[0]?.textBoxContent?.blocks ?? [])).toEqual([
				expected + (index === 0 ? ' header' : ' footer'),
			]);
			expect(images[0]?.widthPx).toBe(192);
			expect(images[0]?.heightPx).toBe(96);
		}
		expect(listRevisions(reopened.model)).toEqual([]);
	}
});

it('does not project changes into a structurally different fallback textbox', async () => {
	const revised = await withStoryTextBoxes('A new', true);
	const result = await compareDocuments(
		await withStoryTextBoxes('An old', true),
		revised,
		COMPARE_OPTIONS,
	);
	const archive = await JSZip.loadAsync(result.bytes);
	const header = await archive.file('word/header1.xml')!.async('string');
	expect(result.notCompared).toEqual(expect.arrayContaining(['headersAndFooters', 'textBoxes']));
	expect(header.match(/<w:txbxContent[ >]/g)).toHaveLength(2);
	expect(header).not.toMatch(/<w:(ins|del) /);
	expect(header).toBe(
		await (await JSZip.loadAsync(revised)).file('word/header1.xml')!.async('string'),
	);
});

it('compares a text box as a whole object when compareTextBoxes is off', async () => {
	const result = await compareDocuments(
		await fixture('An old label'),
		await fixture('A new label'),
		{ ...COMPARE_OPTIONS, compareTextBoxes: false },
	);
	expect(result.notCompared).toContain('textBoxes');
	const xml = await (
		await JSZip.loadAsync(result.bytes)
	)
		.file('word/document.xml')!
		.async('string');
	const story = xml.slice(xml.indexOf('<w:txbxContent'), xml.indexOf('</w:txbxContent>'));
	expect(story).not.toMatch(/<w:(ins|del) /);
	const loaded = await loadDocx(result.bytes);
	const accepted = await loadDocx(await loaded.save(acceptAllRevisions(loaded.model)));
	expect(boxText(accepted.model)).toEqual(['A new label']);
	const rejected = await loadDocx(await loaded.save(rejectAllRevisions(loaded.model)));
	expect(boxText(rejected.model)).toEqual(['An old label']);
});
