import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	acceptAllRevisions,
	acceptRevision,
	listRevisions,
	loadDocx,
	rejectAllRevisions,
	rejectRevision,
} from './index';

// Legacy list-number changes, as Word 16 reads them (`__fixtures__/numbering-revisions`): it
// lists each as one "Formatted Bullets and Numbering" revision (Revision.Type 4), and accepting or
// rejecting it only removes it; the list number stays "2." either way.
const fixture = (name: string) =>
	new Uint8Array(readFileSync(join(__dirname, '__fixtures__/numbering-revisions', `${name}.docx`)));
const numPrOf = async (bytes: Uint8Array) => {
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	return [...xml.matchAll(/<w:numPr>.*?<\/w:numPr>/g)].map((match) => match[0])[1]!;
};

describe('legacy list-number changes (w:numberingChange, w:numPr/w:ins)', () => {
	for (const [name, element] of [
		['legacy-numbering-change', 'numberingChange'],
		['legacy-numbering-ins', 'ins'],
	] as const)
		it(`${name}: lists, keeps, accepts and rejects like Word`, async () => {
			const loaded = await loadDocx(fixture(name));
			const entries = listRevisions(loaded.model);
			expect(entries.map((entry) => [entry.kind, entry.author])).toEqual([
				['numberingChange', 'Other Tool'],
			]);
			const paragraph = loaded.model.blocks[1]!;
			expect(paragraph.type === 'paragraph' && paragraph.numbering).toEqual({ numId: 1, level: 0 });
			// Saved untouched, the change stays where Word keeps it.
			const kept = await numPrOf(await loaded.save(loaded.model));
			expect(kept).toContain(`<w:${element} `);
			expect(await numPrOf(fixture(`${name}-resaved`))).toContain(`<w:${element} `);
			for (const resolved of [
				acceptRevision(loaded.model, entries[0]!.id),
				rejectRevision(loaded.model, entries[0]!.id),
				acceptAllRevisions(loaded.model),
				rejectAllRevisions(loaded.model),
			]) {
				expect(listRevisions(resolved)).toEqual([]);
				const block = resolved.blocks[1]!;
				expect(block.type === 'paragraph' && block.numbering).toEqual({ numId: 1, level: 0 });
				expect(await numPrOf(await loaded.save(resolved))).toBe(
					'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>',
				);
			}
		});

	it('writes the change into a new document with its original text', async () => {
		const loaded = await loadDocx(fixture('legacy-numbering-change'));
		const model = structuredClone(loaded.model);
		const { save } = await loadDocx(fixture('remove'));
		expect(await numPrOf(await save(model))).toMatch(
			/<w:numberingChange w:id="\d+" w:author="Other Tool" w:date="2026-12-06T10:00:00Z" w:original="%1\."\/>/,
		);
	});
});
