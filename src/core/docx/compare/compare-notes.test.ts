import JSZip from 'jszip';
import { expect, it } from 'vitest';
import type { DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, docx, texts } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P = 'http://schemas.openxmlformats.org/package/2006/relationships';
type Kind = 'footnote' | 'endnote';
type Sample = readonly [Kind, number, string, string?];

async function fixture(...samples: Sample[]) {
	const body = samples
		.map(
			([kind, id, , anchor]) =>
				'<w:p><w:r><w:t>' +
				(anchor ?? (kind === 'footnote' ? 'Reference one' : 'Reference two')) +
				'</w:t></w:r><w:r><w:' +
				kind +
				'Reference w:id="' +
				id +
				'"/></w:r></w:p>',
		)
		.join('');
	const zip = await JSZip.loadAsync(
		await docx(body || '<w:p><w:r><w:t>Reference one</w:t></w:r></w:p>'),
	);
	const rels: string[] = [];
	for (const kind of ['footnote', 'endnote'] as const) {
		const notes = samples.filter(([type]) => type === kind);
		if (!notes.length) continue;
		const part = kind + 's';
		const blocks = notes
			.map(
				([, id, content]) =>
					'<w:' +
					kind +
					' w:id="' +
					id +
					'"><w:p><w:r><w:' +
					kind +
					'Ref/></w:r><w:r><w:t>' +
					content +
					'</w:t></w:r></w:p></w:' +
					kind +
					'>',
			)
			.join('');
		zip.file(
			'word/' + part + '.xml',
			'<w:' + part + ' xmlns:w="' + W + '">' + blocks + '</w:' + part + '>',
		);
		rels.push(
			'<Relationship Id="' + part + '" Type="' + R + '/' + part + '" Target="' + part + '.xml"/>',
		);
	}
	if (rels.length)
		zip.file(
			'word/_rels/document.xml.rels',
			'<Relationships xmlns="' + P + '">' + rels.join('') + '</Relationships>',
		);
	return zip.generateAsync({ type: 'uint8array' });
}

function visibleNotes(model: DocumentModel): string[] {
	return model.blocks.flatMap((block) =>
		block.type === 'paragraph'
			? block.runs.flatMap((run) => {
					const ref = run.noteReference;
					if (!ref) return [];
					const notes = ref.kind === 'footnote' ? model.footnotes : model.endnotes;
					return texts(notes?.find((note) => note.id === ref.id)?.blocks ?? []);
				})
			: [],
	);
}

it('pairs footnote and endnote references despite different package ids', async () => {
	const original = await fixture(['footnote', 3, 'Old citation'], ['endnote', 4, 'Old appendix']);
	const revised = await fixture(['footnote', 8, 'New citation'], ['endnote', 9, 'New appendix']);
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	expect(result.notCompared).not.toContain('notes');
	const zip = await JSZip.loadAsync(result.bytes);
	expect(await zip.file('word/document.xml')!.async('string')).not.toMatch(/<w:(ins|del) /);
	for (const path of ['footnotes', 'endnotes']) {
		const xml = await zip.file('word/' + path + '.xml')!.async('string');
		expect(xml).toContain('<w:delText>Old</w:delText>');
		expect(xml).toContain('<w:t>New</w:t>');
	}
	for (const [resolve, expected] of [
		[acceptAllRevisions, 'New'],
		[rejectAllRevisions, 'Old'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(visibleNotes(reloaded.model)).toEqual([expected + ' citation', expected + ' appendix']);
	}
});

it('carries a deleted note under a deleted reference and restores it on rejection', async () => {
	const original = await fixture(['footnote', 1, 'Old citation']);
	const revised = await fixture();
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	expect(result.notCompared).not.toContain('notes');
	const zip = await JSZip.loadAsync(result.bytes);
	expect(await zip.file('word/document.xml')!.async('string')).toMatch(
		/<w:del [^>]+><w:r><w:footnoteReference/,
	);
	expect(await zip.file('word/footnotes.xml')!.async('string')).toContain(
		'<w:delText>Old citation</w:delText>',
	);
	for (const [resolve, expected] of [
		[acceptAllRevisions, []],
		[rejectAllRevisions, ['Old citation']],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(visibleNotes(reloaded.model)).toEqual(expected);
	}
});

it('does not match unrelated references that reuse a package-local note id', async () => {
	const original = await fixture(['footnote', 1, 'Removed note', 'Old reference']);
	const revised = await fixture(['footnote', 1, 'Inserted note', 'Another reference']);
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	const zip = await JSZip.loadAsync(result.bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	expect(xml).toMatch(/<w:del [^>]+>[\s\S]*?<w:footnoteReference w:id="2"/);
	expect(xml).toMatch(/<w:ins [^>]+>[\s\S]*?<w:footnoteReference w:id="1"/);
	for (const [resolve, expected] of [
		[acceptAllRevisions, 'Inserted note'],
		[rejectAllRevisions, 'Removed note'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(visibleNotes(reloaded.model)).toEqual([expected]);
	}
});
