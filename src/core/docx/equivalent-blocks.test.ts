import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import type { DocumentModel, Paragraph } from './model';
import { WORD_NS } from './xml';

// A table of contents line as Word saves it: an empty run with properties before the separator.
const ENTRY =
	'<w:p><w:r><w:t>Introduction</w:t></w:r><w:r><w:rPr><w:noProof/><w:webHidden/></w:rPr></w:r>' +
	'<w:r><w:rPr><w:webHidden/></w:rPr><w:t>3</w:t></w:r></w:p>';

async function load() {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${ENTRY}<w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

/** The model as the editor gives it back: empty runs dropped, and the second paragraph edited. */
function fromEditor(model: DocumentModel): DocumentModel {
	const [entry, body] = model.blocks as Paragraph[];
	return {
		...model,
		blocks: [
			{ ...entry!, runs: entry!.runs.filter((run) => run.text !== '') },
			{ ...body!, runs: [{ ...body!.runs[0]!, text: 'Body edited' }] },
		],
	};
}

describe('paragraphs that lost only empty runs', () => {
	it('keeps their source XML when another paragraph is edited', async () => {
		const loaded = await load();
		expect((loaded.model.blocks[0] as Paragraph).runs).toHaveLength(3);
		const bytes = await loaded.save(fromEditor(loaded.model));
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain(ENTRY);
		expect(xml).toContain('Body edited');
	});

	it('still writes a paragraph whose visible content changed', async () => {
		const loaded = await load();
		const model = fromEditor(loaded.model);
		const entry = model.blocks[0] as Paragraph;
		model.blocks[0] = { ...entry, runs: [{ ...entry.runs[0]!, text: 'Preface' }, entry.runs[1]!] };
		const bytes = await loaded.save(model);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain('Preface');
		expect(xml).not.toContain('Introduction');
	});
});

describe('paragraphs whose run was split and given back as it was', () => {
	// A format change taken back (Reject on a reviewer's own bold) leaves the run in two pieces, the
	// first with the empty properties snapshot it was restored from.
	const restored = `<w:rPr xmlns:w="${WORD_NS}"/>`;
	const split = (model: DocumentModel, first: object) => {
		const [entry, body] = model.blocks as Paragraph[];
		const run = body!.runs[0]!;
		return {
			...model,
			blocks: [
				{
					...entry!,
					runs: [{ ...entry!.runs[0]!, text: 'Introduction edited' }, ...entry!.runs.slice(1)],
				},
				{
					...body!,
					runs: [
						{ ...run, ...first, text: 'Bo' },
						{ ...run, text: 'dy' },
					],
				},
			],
		};
	};

	it('keeps the source XML of the paragraph', async () => {
		for (const first of [{}, { restoredRunPropertiesXml: restored }]) {
			const loaded = await load();
			const bytes = await loaded.save(split(loaded.model, first));
			const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
			expect(xml).toContain('Introduction edited');
			expect(xml).toContain('<w:p><w:r><w:t>Body</w:t></w:r></w:p>');
		}
	});

	it('still writes pieces that differ', async () => {
		const loaded = await load();
		const bytes = await loaded.save(split(loaded.model, { bold: true }));
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain('<w:b/>');
	});
});
