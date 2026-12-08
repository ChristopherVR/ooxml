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
