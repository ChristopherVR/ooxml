import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { convertPdf } from './index';

async function convert(name: string) {
	const source = await readFile(new URL(`./__fixtures__/issue-${name}.pdf`, import.meta.url));
	const { docx } = await convertPdf(source);
	return JSZip.loadAsync(docx);
}

async function documentOf(name: string) {
	return (await convert(name)).file('word/document.xml')!.async('string');
}

it('measures a list item space before with the item text face, not the bullet face (#697)', async () => {
	const document = await documentOf('697-list-marker-face');
	const before = [...document.matchAll(/<w:spacing w:before="(\d+)"/g)].map((match) =>
		Number(match[1]),
	);
	// Twenty items with 20 pt (400 twips) of space before; the MS Mincho bullet added 50 twips.
	expect(before).toHaveLength(20);
	for (const value of before) expect(Math.abs(value - 400)).toBeLessThanOrEqual(5);
});

it("keeps the later pages' own top when page 1 starts higher (#696)", async () => {
	const zip = await convert('696-first-page-starts-higher');
	const document = await zip.file('word/document.xml')!.async('string');
	const sections = document.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/g) ?? [];
	expect(sections).toHaveLength(1);
	const section = sections[0]!;
	// Page 1's first line sets the top margin (56.3 pt) and the section has a different first page.
	expect(section).toContain('<w:titlePg/>');
	expect(Number(section.match(/w:top="(\d+)"/)?.[1])).toBe(1126);
	expect(section).not.toContain('w:type="first"');
	// The other pages' header reaches down to their first line (96.5 pt baseline, about 1719 twips).
	const id = section.match(/<w:headerReference w:type="default" r:id="(\w+)"/)?.[1];
	const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
	const target = rels.match(new RegExp(`Id="${id}"[^>]*Target="([^"]+)"`))?.[1];
	const header = await zip.file(`word/${target}`)!.async('string');
	const distance = Number(section.match(/w:header="(\d+)"/)?.[1]);
	const line = Number(header.match(/w:line="(\d+)" w:lineRule="exact"/)?.[1]);
	expect(Math.abs(distance + line - 1719)).toBeLessThanOrEqual(10);
});
