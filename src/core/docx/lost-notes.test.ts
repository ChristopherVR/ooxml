import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import type { DocumentModel, Paragraph } from './model';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const PNG =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const picture = `<w:r><w:drawing><wp:inline><wp:extent cx="9525" cy="9525"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const note = (id: number, content: string) =>
	`<w:footnote w:id="${id}"><w:p>${content}</w:p></w:footnote>`;

/** Notes 1 (picture) and 2 (text) are referred to; note 3 (picture) is not. */
async function load() {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p>${run('One')}<w:r><w:footnoteReference w:id="1"/></w:r></w:p><w:p>${run('Two')}<w:r><w:footnoteReference w:id="2"/></w:r></w:p></w:body></w:document>`,
	);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${W}" xmlns:r="${R}" xmlns:a="${A}" xmlns:pic="${PIC}" xmlns:wp="${WP}">${note(1, run('first') + picture)}${note(2, run('second'))}${note(3, run('third') + picture)}</w:footnotes>`,
	);
	zip.file('word/media/p.png', PNG, { base64: true });
	const relationships = (content: string) =>
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${content}</Relationships>`;
	zip.file(
		'word/_rels/document.xml.rels',
		relationships(`<Relationship Id="rId2" Type="${R}/footnotes" Target="footnotes.xml"/>`),
	);
	zip.file(
		'word/_rels/footnotes.xml.rels',
		relationships(`<Relationship Id="rId1" Type="${R}/image" Target="media/p.png"/>`),
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

const withoutReference = (model: DocumentModel, id: string): DocumentModel => ({
	...model,
	blocks: (model.blocks as Paragraph[]).map((block) => ({
		...block,
		runs: block.runs.filter((entry) => entry.noteReference?.id !== id),
	})),
});

describe('a note that nothing refers to any more', () => {
	const ids = async (change: (model: DocumentModel) => DocumentModel) => {
		const loaded = await load();
		const zip = await JSZip.loadAsync(await loaded.save(change(loaded.model)));
		const xml = await zip.file('word/footnotes.xml')!.async('string');
		return [...xml.matchAll(/<w:footnote w:id="(\d+)"/g)].map(([, id]) => id);
	};

	it('is not saved when it holds a picture: Word does not open such a file', async () => {
		expect(await ids((model) => withoutReference(model, '1'))).toEqual(['2', '3']);
	});

	it('stays when it is text alone, or was in the file like that', async () => {
		expect(await ids((model) => withoutReference(model, '2'))).toEqual(['1', '2', '3']);
	});

	it('is not saved when it came with a paste that was deleted again', async () => {
		const added = await ids((model) => {
			const first = model.footnotes!.find((entry) => entry.id === '1')!;
			return { ...model, footnotes: [...model.footnotes!, { ...first, id: '9' }] };
		});
		expect(added).toEqual(['1', '2', '3']);
	});
});
