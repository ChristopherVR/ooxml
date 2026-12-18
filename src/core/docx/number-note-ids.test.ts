import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument, loadDocx, saveDocx, type DocumentModel, type Paragraph } from './index';
import { numberNoteIds } from './number-note-ids';

const reference = (id: string, kind: 'footnote' | 'endnote' = 'footnote'): Paragraph => ({
	type: 'paragraph',
	id: `${kind}-${id}-${serial++}`,
	runs: [{ text: 'Text' }, { text: '', noteReference: { kind, id } }],
});
let serial = 0;
const note = (id: string, text: string) => ({
	id,
	blocks: [{ type: 'paragraph' as const, id: `fn${id}-p0`, runs: [{ text }] }],
});
const model = (extra: Partial<DocumentModel>): DocumentModel => ({ ...createDocument(), ...extra });

it('leaves note ids that Word accepts alone', () => {
	const source = model({ blocks: [reference('32767')], footnotes: [note('32767', 'a')] });
	expect(numberNoteIds(source)).toBe(source);
});

it('gives each kind small ids that no note, separator or note of the source has', () => {
	const source = model({
		blocks: [reference('40000'), reference('2'), reference('1500000000', 'endnote')],
		footnotes: [note('2', 'b'), note('40000', 'a')],
		endnotes: [note('1500000000', 'e')],
		footnoteSeparators: { separator: note('3', '') },
	});
	const result = numberNoteIds(source, model({ footnotes: [note('4', 'deleted')] }));
	expect(result.footnotes!.map((item) => item.id)).toEqual(['2', '5']);
	expect(result.endnotes!.map((item) => item.id)).toEqual(['2']);
	expect(result.blocks.map((block) => (block as Paragraph).runs[1]!.noteReference!.id)).toEqual([
		'5',
		'2',
		'2',
	]);
});

// Word 16 calls a file with two references to one footnote corrupt.
it('saves a second reference to a note as a copy of the note', async () => {
	const bytes = await saveDocx(
		model({ blocks: [reference('1'), reference('1')], footnotes: [note('1', 'Same')] }),
	);
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	const ids = [...xml.matchAll(/footnoteReference w:id="(\d+)"/g)].map((match) => match[1]);
	expect(ids).toEqual(['1', '2']);
	const notes = (await loadDocx(bytes)).model.footnotes!;
	expect(notes.map((item) => (item.blocks[0] as Paragraph).runs.at(-1)!.text)).toEqual([
		'Same',
		'Same',
	]);
});
