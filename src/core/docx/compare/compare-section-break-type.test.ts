import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { createDocument, type SectionProperties } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { saveDocx } from '../save';
import { bodyText, COMPARE_OPTIONS, p } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

type BreakType = SectionProperties['type'];
type SectionIndex = 0 | 1;

const sectionText = ['First section', 'Last section'] as const;

async function withSectionBreak(index: SectionIndex, type?: BreakType, top = 960) {
	const section = `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ''}<w:pgMar w:top="${top}" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;
	const [firstText, lastText] = sectionText;
	const defaultSection = '<w:sectPr/>';
	const firstParagraph = p(firstText).replace(
		'<w:p>',
		`<w:p><w:pPr>${index === 0 ? section : defaultSection}</w:pPr>`,
	);
	const body = `<w:body>${firstParagraph}${p(lastText)}${index === 1 ? section : defaultSection}</w:body>`;
	const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
	const xml = await zip.file('word/document.xml')!.async('string');
	zip.file('word/document.xml', xml.replace(/<w:body\s*\/>|<w:body>[\s\S]*?<\/w:body>/u, body));
	return zip.generateAsync({ type: 'uint8array' });
}

async function sectionSnapshot(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	return xml.match(/<w:sectPrChange[^>]*>([\s\S]*?)<\/w:sectPrChange>/)?.[1];
}

const cases: ReadonlyArray<{
	index: SectionIndex;
	before?: BreakType;
	after?: BreakType;
}> = [
	{ index: 0, after: 'continuous' },
	{ index: 1, after: 'oddPage' },
	{ index: 1, before: 'nextPage', after: 'evenPage' },
	{ index: 0, before: 'continuous' },
];

it.each(cases)(
	'resolves section $index break $before to $after after saving and reopening',
	async ({ index, before, after }) => {
		const result = await compareDocuments(
			await withSectionBreak(index, before),
			await withSectionBreak(index, after),
			COMPARE_OPTIONS,
		);
		expect(result.notCompared).not.toContain('sections');
		const reopened = await loadDocx(result.bytes);
		expect(listRevisions(reopened.model)).toEqual([
			expect.objectContaining({ kind: 'sectionChange' }),
		]);

		for (const [resolve, selected] of [
			[acceptAllRevisions, after],
			[rejectAllRevisions, before],
		] as const) {
			const loaded = await loadDocx(result.bytes);
			const restored = await loadDocx(await loaded.save(resolve(loaded.model)));
			expect(restored.model.sections?.map((section) => section.type)).toEqual(
				index === 0 ? [selected ?? 'nextPage', 'nextPage'] : ['nextPage', selected ?? 'nextPage'],
			);
			expect(restored.model.sections?.[index]?.marginTopTwips).toBe(960);
			expect(bodyText(restored.model)).toEqual(sectionText);
			expect(listRevisions(restored.model)).toEqual([]);
		}
		expect(await sectionSnapshot(result.bytes)).toContain(
			`<w:type w:val="${before ?? 'nextPage'}"/>`,
		);
	},
);

it('does not record a break type when only another section property changes', async () => {
	const original = await withSectionBreak(1, 'continuous', 960);
	const revised = await withSectionBreak(1, 'continuous', 1040);
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	const snapshot = await sectionSnapshot(result.bytes);
	expect(snapshot).toContain('<w:pgMar');
	expect(snapshot).not.toContain('<w:type');
	const reopened = await loadDocx(result.bytes);
	const restored = await loadDocx(await reopened.save(rejectAllRevisions(reopened.model)));
	expect(restored.model.sections?.[1]).toMatchObject({ type: 'continuous', marginTopTwips: 960 });
});
