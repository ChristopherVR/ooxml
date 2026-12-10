import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import { equivalentBlocks } from './equivalent-blocks';
import type { DocumentModel, Paragraph, TextRun } from './model';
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

describe('equivalentBlocks', () => {
	const paragraph = (runs: TextRun[]): Paragraph => ({ type: 'paragraph', id: 'p', runs });
	const text: TextRun = { text: 'Introduction' };
	const empty: TextRun = { text: '', noProof: true };

	it('holds a source paragraph whose empty runs the edited one lost', () => {
		expect(equivalentBlocks(paragraph([text]), paragraph([text, empty]))).toBe(true);
	});

	it('does not hold an empty run inserted in the edited paragraph', () => {
		expect(equivalentBlocks(paragraph([text, empty]), paragraph([text]))).toBe(false);
	});

	it('does not hold an empty run whose formatting changed', () => {
		const changed = { ...empty, bold: true };
		expect(equivalentBlocks(paragraph([text, changed]), paragraph([text, empty]))).toBe(false);
	});

	const meaningful: [string, TextRun][] = [
		[
			'a formatting revision',
			{ ...empty, formatRevision: { id: '1', kind: 'formatChange', author: 'A' } },
		],
		['an insertion', { ...empty, insertion: { id: '2', kind: 'insert', author: 'A' } }],
		['an empty-result simple field', { text: '', field: { instr: ' PAGE ', simple: true } }],
		['a simple field boundary', { text: '', fieldInstanceId: 'f1' }],
		['field flags', { text: '', fieldFlags: { dirty: true } }],
		['a bidi wrapper', { text: '', bidiControls: [{ kind: 'dir', direction: 'rtl' }] }],
	];
	it.each(meaningful)('does not drop an empty run holding %s', (_, run) => {
		expect(equivalentBlocks(paragraph([text]), paragraph([text, run]))).toBe(false);
	});
});

describe('a simple field with an empty result', () => {
	const FIELD = '<w:p><w:r><w:t>Page </w:t></w:r><w:fldSimple w:instr=" PAGE "/></w:p>';

	it('is rewritten when the edit deleted the field', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}"><w:body>${FIELD}<w:sectPr/></w:body></w:document>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const paragraph = loaded.model.blocks[0] as Paragraph;
		// The reader keeps an empty-result simple field as field markers, which are no empty runs.
		expect(paragraph.runs.some((run) => run.fieldCode === ' PAGE ')).toBe(true);
		const runs = paragraph.runs.filter((run) => !run.fieldChar && run.fieldCode === undefined);
		const bytes = await loaded.save({ ...loaded.model, blocks: [{ ...paragraph, runs }] });
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain('Page ');
		expect(xml).not.toContain('fldSimple');
	});
});
