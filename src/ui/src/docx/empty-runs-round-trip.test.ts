// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, type Paragraph } from 'ooxml-core/docx';
import { docToModel, modelToDoc } from './model-adapter';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// A table of contents line as Word saves it: an empty run with properties before the page number.
const ENTRY =
	'<w:p><w:r><w:t>Introduction</w:t></w:r><w:r><w:rPr><w:noProof/><w:webHidden/></w:rPr></w:r>' +
	'<w:r><w:rPr><w:webHidden/></w:rPr><w:t>3</w:t></w:r></w:p>';

async function load(paragraph: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${paragraph}<w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

describe('empty runs through the editor', () => {
	it('drops a formatting-only empty run and keeps its paragraph source on save', async () => {
		const loaded = await load(ENTRY);
		expect((loaded.model.blocks[0] as Paragraph).runs).toHaveLength(3);
		// Read back without a previous document, as collaboration and the header and footer editor
		// do: the editor has no node for a run without content, so it comes back without it.
		const back = docToModel(modelToDoc(loaded.model), loaded.model);
		expect((back.blocks[0] as Paragraph).runs.map((run) => run.text)).toEqual([
			'Introduction',
			'3',
		]);
		const body = back.blocks[1] as Paragraph;
		back.blocks[1] = { ...body, runs: [{ ...body.runs[0]!, text: 'Body edited' }] };
		const bytes = await loaded.save(back);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain(ENTRY);
		expect(xml).toContain('Body edited');
	});
});
