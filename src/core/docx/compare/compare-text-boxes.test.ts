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
