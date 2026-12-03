import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { convertPdf } from './index';

async function convert(name: string) {
	const source = await readFile(new URL(`./__fixtures__/issue-${name}.pdf`, import.meta.url));
	const { docx } = await convertPdf(source);
	const zip = await JSZip.loadAsync(docx);
	return zip.file('word/document.xml')!.async('string');
}

it('measures a list item space before with the item text face, not the bullet face (#697)', async () => {
	const document = await convert('697-list-marker-face');
	const before = [...document.matchAll(/<w:spacing w:before="(\d+)"/g)].map((match) =>
		Number(match[1]),
	);
	// Twenty items with 20 pt (400 twips) of space before; the MS Mincho bullet added 50 twips.
	expect(before).toHaveLength(20);
	for (const value of before) expect(Math.abs(value - 400)).toBeLessThanOrEqual(5);
});
