import JSZip from 'jszip';
import { expect, it } from 'vitest';
import type { SectionProperties } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, docx, p } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

type Tray = SectionProperties['paperSource'];

async function documentWithTrays(tray: Tray) {
	const zip = await JSZip.loadAsync(await docx(p('Section text')));
	const xml = await zip.file('word/document.xml')!.async('string');
	const attributes = (['first', 'other'] as const)
		.filter((name) => tray?.[name] !== undefined)
		.map((name) => ` w:${name}="${tray?.[name]}"`)
		.join('');
	zip.file(
		'word/document.xml',
		xml.replace(
			'<w:sectPr/>',
			`<w:sectPr><w:pgMar w:top="960"/>${tray ? `<w:paperSrc${attributes}/>` : ''}</w:sectPr>`,
		),
	);
	return zip.generateAsync({ type: 'uint8array' });
}

it.each<{ mode: string; before: Tray; after: Tray; snapshot: string }>([
	{
		mode: 'changes both trays',
		before: { first: 1, other: 2 },
		after: { first: 3, other: 4 },
		snapshot: '<w:paperSrc w:first="1" w:other="2"/>',
	},
	{
		mode: 'adds an explicit first-page tray',
		before: undefined,
		after: { first: 1 },
		snapshot: '<w:paperSrc/>',
	},
	{
		mode: 'removes an explicit non-first-page tray',
		before: { other: 2 },
		after: undefined,
		snapshot: '<w:paperSrc w:other="2"/>',
	},
])(
	'tracks printer-tray page setup when the revision $mode',
	async ({ before, after, snapshot }) => {
		const result = await compareDocuments(
			await documentWithTrays(before),
			await documentWithTrays(after),
			COMPARE_OPTIONS,
		);
		expect(result.notCompared).not.toContain('sections');
		expect(listRevisions(result.model)).toEqual([
			expect.objectContaining({ kind: 'sectionChange' }),
		]);
		const zip = await JSZip.loadAsync(result.bytes);
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml.match(/<w:sectPrChange[^>]*>([\s\S]*?)<\/w:sectPrChange>/)?.[1]).toContain(snapshot);
		for (const [resolve, expected] of [
			[acceptAllRevisions, after],
			[rejectAllRevisions, before],
		] as const) {
			const loaded = await loadDocx(result.bytes);
			const reopened = await loadDocx(await loaded.save(resolve(loaded.model)));
			expect(reopened.model.sections?.[0]?.paperSource).toEqual(expected);
			expect(reopened.model.sections?.[0]?.marginTopTwips).toBe(960);
			expect(listRevisions(reopened.model)).toEqual([]);
		}
	},
);

it('keeps revised tray settings without tracking when formatting comparison is disabled', async () => {
	const result = await compareDocuments(
		await documentWithTrays({ first: 1 }),
		await documentWithTrays({ first: 3 }),
		{ ...COMPARE_OPTIONS, compareFormatting: false },
	);
	expect(result.notCompared).toContain('sections');
	expect(listRevisions(result.model)).toEqual([]);
	expect(result.model.sections?.[0]?.paperSource).toEqual({ first: 3 });
});
