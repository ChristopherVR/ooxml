// A document part stored as UTF-16 (legal XML) loads like its UTF-8 original, and the save writes
// it back as a well-formed UTF-8 part.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, saveDocx, type DocumentModel } from './index';

const TEXT = 'Scope: café 中文 😀';
const ADDED = 'Added after the load';

function utf16(value: string, order: 'le' | 'be', bom: boolean): Uint8Array {
	const out = new Uint8Array((value.length + (bom ? 1 : 0)) * 2);
	const view = new DataView(out.buffer);
	let at = 0;
	const put = (unit: number) => {
		view.setUint16(at, unit, order === 'le');
		at += 2;
	};
	if (bom) put(0xfeff);
	for (let i = 0; i < value.length; i++) put(value.charCodeAt(i));
	return out;
}

const paragraphs = (model: DocumentModel) =>
	model.blocks.flatMap((block) =>
		block.type === 'paragraph' ? [block.runs.map((run) => run.text).join('')] : [],
	);

/** A one-paragraph document whose document part is stored in UTF-16. */
async function utf16Docx(order: 'le' | 'be', bom: boolean): Promise<Uint8Array> {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: TEXT }] }];
	const zip = await JSZip.loadAsync(await saveDocx(model));
	const xml = await zip.file('word/document.xml')!.async('string');
	const declared = xml.replace(
		/^<\?xml[^>]*\?>/u,
		'<?xml version="1.0" encoding="UTF-16" standalone="yes"?>',
	);
	zip.file('word/document.xml', utf16(declared, order, bom));
	return zip.generateAsync({ type: 'uint8array' });
}

describe.each([
	['UTF-16 LE with a BOM', 'le', true],
	['UTF-16 BE with a BOM', 'be', true],
	['UTF-16 LE without a BOM', 'le', false],
] as const)('a document part stored as %s', (_name, order, bom) => {
	it('loads its text, and an edit saves a well-formed UTF-8 part', async () => {
		const source = await utf16Docx(order, bom);
		const loaded = await loadDocx(source);
		expect(paragraphs(loaded.model)).toEqual([TEXT]);
		// Unedited, the part is kept as it was stored.
		const kept = await (await JSZip.loadAsync(await loaded.save())).file('word/document.xml')!;
		const original = await (await JSZip.loadAsync(source)).file('word/document.xml')!;
		expect(await kept.async('uint8array')).toEqual(await original.async('uint8array'));
		// Edited, it is written again as UTF-8 text.
		const edited = structuredClone(loaded.model);
		edited.blocks.push({ type: 'paragraph', id: 'p2', runs: [{ text: ADDED }] });
		const bytes = await loaded.save(edited);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).not.toMatch(/encoding="UTF-16"/iu);
		expect(xml).toContain(TEXT);
		expect(paragraphs((await loadDocx(bytes)).model)).toEqual([TEXT, ADDED]);
	});
});
