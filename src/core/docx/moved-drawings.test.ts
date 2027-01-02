import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, newChartImage, newDocxChart, saveDocx } from './index';
import type { Block, DocumentModel, InlineImage, Paragraph, TextRun } from './model';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PNG =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
/** WordArt of Word 2003, filled with a picture that only its markup names. */
const wordArt = (name: string) =>
	`<w:r><w:pict><v:shape id="${name}" coordsize="100,100" path="m,l100,100e" style="position:absolute;width:80pt;height:40pt"><v:fill r:id="rId1" type="tile"/><v:textpath on="t" style="font-family:Arial" string="${name}"/></v:shape></w:pict></w:r>`;

async function load() {
	const zip = new JSZip();
	const relationships = (content: string) =>
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${content}</Relationships>`;
	const image = `<Relationship Id="rId1" Type="${R}/image" Target="media/p.png"/>`;
	const root = `xmlns:w="${W}" xmlns:r="${R}" xmlns:v="urn:schemas-microsoft-com:vml"`;
	zip.file(
		'word/document.xml',
		`<w:document ${root}><w:body><w:p><w:r><w:t>One</w:t></w:r>${wordArt('Body')}</w:p><w:p><w:r><w:t>Two</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p></w:body></w:document>`,
	);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes ${root}><w:footnote w:id="1"><w:p>${wordArt('Note')}</w:p></w:footnote></w:footnotes>`,
	);
	zip.file('word/media/p.png', PNG, { base64: true });
	zip.file(
		'word/_rels/document.xml.rels',
		relationships(`${image}<Relationship Id="rId2" Type="${R}/footnotes" Target="footnotes.xml"/>`),
	);
	zip.file('word/_rels/footnotes.xml.rels', relationships(image.replace('rId1', 'rId7')));
	const notes = await zip.file('word/footnotes.xml')!.async('string');
	zip.file('word/footnotes.xml', notes.replace('rId1', 'rId7'));
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}
type Loaded = Awaited<ReturnType<typeof loadDocx>>;

const imageOf = (blocks: readonly Block[]): InlineImage =>
	(blocks as Paragraph[]).flatMap(({ runs }) => runs).find((run) => run.image)!.image!;
const added = (...runs: TextRun[]): Paragraph => ({ type: 'paragraph', id: 'added', runs });

async function parts(loaded: Loaded, model: DocumentModel) {
	const zip = await JSZip.loadAsync(await loaded.save(model));
	return {
		body: await zip.file('word/document.xml')!.async('string'),
		relationships: await zip.file('word/_rels/document.xml.rels')!.async('string'),
	};
}

describe('a drawing that only the markup of the file describes', () => {
	it('keeps it when Enter is pressed in front of it', async () => {
		const loaded = await load();
		const [first, second] = loaded.model.blocks as [Paragraph, Paragraph];
		const { body, relationships } = await parts(loaded, {
			...loaded.model,
			blocks: [{ ...first, runs: first.runs.slice(0, 1) }, added(...first.runs.slice(1)), second],
		});
		expect(body.match(/<w:pict>/g)).toHaveLength(1);
		expect(body).toContain('string="Body"');
		expect(body).toMatch(/<v:fill r:id="rId1"/);
		// Word refuses a file with a relationship to nothing.
		expect(relationships).not.toContain('Target=""');
	});

	it('keeps it when it moves in its paragraph', async () => {
		const loaded = await load();
		const [first, second] = loaded.model.blocks as [Paragraph, Paragraph];
		const [text, drawing] = first.runs as [TextRun, TextRun];
		const { body } = await parts(loaded, {
			...loaded.model,
			blocks: [{ ...first, runs: [{ text: 'O' }, drawing, { ...text, text: 'ne' }] }, second],
		});
		expect(body.match(/string="Body"/g)).toHaveLength(1);
		expect(body.indexOf('string="Body"')).toBeLessThan(body.indexOf('>ne<'));
	});

	it('is copied to another place with it', async () => {
		const loaded = await load();
		const [first, second] = loaded.model.blocks as [Paragraph, Paragraph];
		const image = imageOf([first]);
		const { body, relationships } = await parts(loaded, {
			...loaded.model,
			blocks: [
				first,
				second,
				added({ text: '', image: { ...image, placement: { ...image.placement!, offsetXPx: 20 } } }),
			],
		});
		expect(body.match(/string="Body"/g)).toHaveLength(2);
		expect(body).toContain('margin-left:15pt');
		expect(relationships).not.toContain('Target=""');
	});

	it('takes what it names along when it moves out of a note', async () => {
		const loaded = await load();
		const [note] = loaded.model.footnotes!;
		const image = imageOf(note!.blocks);
		const [paragraph] = note!.blocks as [Paragraph];
		const { body, relationships } = await parts(loaded, {
			...loaded.model,
			blocks: [...loaded.model.blocks, added({ text: '', image })],
			footnotes: [{ ...note!, blocks: [{ ...paragraph, runs: [{ text: 'Note' }] }] }],
		});
		// Both are artwork that is not drawn: it is the one that left its place.
		expect(body).toContain('string="Note"');
		const id = /<v:fill r:id="(\w+)"[^>]*\/><v:textpath[^>]*string="Note"/.exec(body)![1];
		expect(relationships).toMatch(new RegExp(`Id="${id}"[^>]*Target="media/p.png"`));
	});

	it('is text where the file does not have it', async () => {
		const loaded = await load();
		const image: InlineImage = {
			...imageOf(loaded.model.blocks),
			shape: { preset: 'custom', legacyVml: true },
			altText: 'Other',
		};
		const { body, relationships } = await parts(loaded, {
			...loaded.model,
			blocks: [...loaded.model.blocks, added({ text: '', image })],
		});
		expect(body).toContain('>Other</w:t>');
		expect(relationships).not.toContain('Target=""');
	});

	it('is SmartArt with the parts that it had', async () => {
		const loaded = await loadDocx(
			readFileSync(path.join(__dirname, '__fixtures__/smartart-word.docx')),
		);
		const holds = (block: Block) =>
			block.type === 'paragraph' && block.runs.some(({ image }) => image?.diagram);
		const { blocks } = loaded.model;
		const at = blocks.findIndex(holds);
		const saved = await loaded.save({
			...loaded.model,
			blocks: [
				...blocks.map((block, index) =>
					index === at ? { ...(block as Paragraph), runs: [{ text: 'Moved' }] } : block,
				),
				added({ text: '', image: imageOf([blocks[at]!]) }),
			],
		});
		const again = (await loadDocx(saved)).model.blocks;
		expect(again.findIndex(holds)).toBe(again.length - 1);
		expect(imageOf(again.slice(-1)).diagram!.nodes).toEqual(imageOf([blocks[at]!]).diagram!.nodes);
	});
});

describe('a chart of the file', () => {
	it('keeps its part when it moves to another paragraph', async () => {
		const chart: TextRun = { text: '', image: newChartImage(newDocxChart()) };
		const loaded = await loadDocx(
			await saveDocx({ ...createDocument(), blocks: [added({ text: 'One' }, chart)] }),
		);
		const [first] = loaded.model.blocks as [Paragraph];
		const saved = await loaded.save({
			...loaded.model,
			blocks: [{ ...first, runs: first.runs.slice(0, 1) }, added(...first.runs.slice(1))],
		});
		const { model } = await loadDocx(saved);
		expect(imageOf(model.blocks).chart?.partName).toBe(imageOf([first]).chart!.partName);
	});

	it.each([
		['where it was and in another paragraph', true],
		['in two other paragraphs', false],
	])('is written once when a model has it %s', async (_name, stays) => {
		const chart: TextRun = { text: '', image: newChartImage(newDocxChart()) };
		const loaded = await loadDocx(
			await saveDocx({ ...createDocument(), blocks: [added({ text: 'One' }, chart)] }),
		);
		const [first] = loaded.model.blocks as [Paragraph];
		const again = added(...first.runs.filter(({ image }) => image));
		const { body } = await parts(loaded, {
			...loaded.model,
			blocks: [
				stays ? first : { ...first, runs: first.runs.filter(({ image }) => !image) },
				{ ...again, id: 'second' },
				...(stays ? [] : [{ ...again, id: 'third' }]),
			],
		});
		// Word does not open a file where two drawings have the same chart part.
		expect(body.match(/<c:chart /g)).toHaveLength(1);
	});
});
