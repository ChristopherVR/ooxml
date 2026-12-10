import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, docx, texts } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** A body whose paragraphs may hold a footnote reference; `notes` are the footnotes the part has. */
async function withNotes(body: string, notes: Record<string, string>): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await docx(body));
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${W}">` +
			Object.entries(notes)
				.map(
					([id, text]) =>
						`<w:footnote w:id="${id}"><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:footnote>`,
				)
				.join('') +
			'</w:footnotes>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>',
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const para = (text: string, ref?: string) =>
	`<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r>${
		ref ? `<w:r><w:footnoteReference w:id="${ref}"/></w:r>` : ''
	}</w:p>`;

const references = (model: DocumentModel) =>
	model.blocks.flatMap((block) =>
		block.type === 'paragraph'
			? block.runs.flatMap((run) => (run.noteReference ? [run.noteReference.id] : []))
			: [],
	);

async function resolve(bytes: Uint8Array, mode: 'accept' | 'reject') {
	const loaded = await loadDocx(bytes);
	const model =
		mode === 'accept' ? acceptAllRevisions(loaded.model) : rejectAllRevisions(loaded.model);
	return (await loadDocx(await loaded.save(model))).model;
}

describe('compareDocuments notes without content', () => {
	it('compares a deleted reference whose note is missing as an empty note', async () => {
		const original = await withNotes(para('Alpha with a note', '1') + para('Beta paragraph', '2'), {
			2: 'Kept note text',
		});
		const revised = await withNotes(para('Alpha without it') + para('Beta paragraph', '2'), {
			2: 'Kept note text',
		});
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('notes');
		expect(result.warnings.join(' ')).not.toMatch(/footnote/i);
		expect(listRevisions(result.model).length).toBeGreaterThan(0);
		const accepted = await resolve(result.bytes, 'accept');
		expect(texts(accepted.blocks)).toEqual(['Alpha without it', 'Beta paragraph']);
		expect(references(accepted)).toHaveLength(1);
		const rejected = await resolve(result.bytes, 'reject');
		expect(texts(rejected.blocks)).toEqual(['Alpha with a note', 'Beta paragraph']);
		expect(references(rejected)).toHaveLength(2);
		// The restored reference has a note to point at, as Word's repair gives it.
		for (const id of references(rejected))
			expect(rejected.footnotes?.some((note) => note.id === id)).toBe(true);
	});

	it('gives a revised reference without a note an empty note', async () => {
		const original = await withNotes(para('Alpha paragraph text'), {});
		const revised = await withNotes(para('Alpha paragraph text', '5'), {});
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('notes');
		const [id] = references(result.model);
		expect(result.model.footnotes?.some((note) => note.id === id)).toBe(true);
		expect(references(await resolve(result.bytes, 'accept'))).toHaveLength(1);
		expect(references(await resolve(result.bytes, 'reject'))).toHaveLength(0);
	});
});
