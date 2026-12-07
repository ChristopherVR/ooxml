import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, sectionsOf, type DocumentModel } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocumentModel } from './layout';
import { createFakeMeasurer } from './measure';
import { headerFooterForPage, pageNumberValues } from './page-fields';
import type { LayoutPageBox } from './result';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const CONTENT_TYPES =
	'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const PAGE =
	'<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>';

/** One page in a first section, then a second section of `type`; `<w:pgNumType>` attributes per section. */
async function twoSections(first: string, type: string, second: string, evenAndOdd: boolean) {
	const zip = new JSZip();
	zip.file('[Content_Types].xml', CONTENT_TYPES);
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:p><w:pPr><w:sectPr>${PAGE}<w:pgNumType ${first}/></w:sectPr></w:pPr>` +
			`<w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p>` +
			`<w:sectPr><w:type w:val="${type}"/>${PAGE}<w:pgNumType ${second}/></w:sectPr></w:body></w:document>`,
	);
	if (evenAndOdd)
		zip.file('word/settings.xml', `<w:settings ${NS}><w:evenAndOddHeaders/></w:settings>`);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { pages } = layoutDocumentModel(model, createFakeMeasurer());
	return {
		numbers: pageNumberValues(model, pages),
		blank: pages.map((page) => Boolean(page.blank)),
	};
}

// Each case was exported to PDF by Word 16: the side of a page follows its number.
describe('page sides follow page numbers', () => {
	it.each([
		[
			'nextPage restart repeating the side, odd/even headers',
			'',
			'nextPage',
			'w:start="1"',
			true,
			[1, 2, 1],
		],
		[
			'nextPage restart repeating the side, one header',
			'',
			'nextPage',
			'w:start="1"',
			false,
			[1, 1],
		],
		['nextPage restart on the other side', '', 'nextPage', 'w:start="2"', true, [1, 2]],
		[
			'oddPage restart of the wrong parity, odd/even headers',
			'',
			'oddPage',
			'w:start="2"',
			true,
			[1, 2, 3],
		],
		[
			'oddPage restart of the wrong parity, one header',
			'',
			'oddPage',
			'w:start="2"',
			false,
			[1, 3],
		],
		['evenPage restart of the wrong parity', '', 'evenPage', 'w:start="3"', true, [1, 4]],
		['oddPage after a page numbered 2', 'w:start="2"', 'oddPage', '', true, [2, 3]],
		['oddPage after a page numbered 1', '', 'oddPage', '', false, [1, 2, 3]],
	] as const)('%s', async (_, first, type, second, evenAndOdd, numbers) => {
		const result = await twoSections(first, type, second, evenAndOdd);
		expect(result.numbers).toEqual(numbers);
		expect(result.blank).toEqual(numbers.map((_, index) => numbers.length === 3 && index === 1));
	});

	it('uses a shared continuous restart for the next implicit odd section', async () => {
		const zip = new JSZip();
		zip.file('[Content_Types].xml', CONTENT_TYPES);
		zip.file(
			'word/document.xml',
			`<w:document ${NS}><w:body>` +
				`<w:p><w:pPr><w:sectPr>${PAGE}<w:pgNumType w:start="8"/></w:sectPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p>` +
				`<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>${PAGE}<w:pgNumType w:start="3"/></w:sectPr></w:pPr><w:r><w:t>Two</w:t></w:r></w:p>` +
				`<w:p><w:r><w:t>Three</w:t></w:r></w:p><w:sectPr><w:type w:val="oddPage"/>${PAGE}</w:sectPr></w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const { pages } = layoutDocumentModel(model, createFakeMeasurer());
		expect(pages[0]?.sectionIndices).toEqual([0, 1]);
		expect(pages.map((page) => Boolean(page.blank))).toEqual([false, true, false]);
		expect(pageNumberValues(model, pages)).toEqual([8, 4, 5]);
	});

	it('draws no header or footer on an inserted blank page', () => {
		const header = { blocks: [] };
		const model = { sections: [{ headers: { default: header } }] } as unknown as DocumentModel;
		const page = { index: 1, sectionIndex: 0, pageInSection: 1 } as LayoutPageBox;
		expect(headerFooterForPage(model, page, 2, 'headers')).toBe(header);
		expect(headerFooterForPage(model, { ...page, blank: true }, 2, 'headers')).toBeUndefined();
	});

	it.each(['nextPage', 'oddPage'] as const)(
		'counts each page once however many %s sections there are',
		(type) => {
			const lookups = (count: number) => {
				let reads = 0;
				const blocks = Array.from({ length: count }, (_, index) => ({
					type: 'paragraph' as const,
					id: `p${index}`,
					runs: [{ text: 'x' }],
				}));
				const defaults = sectionsOf(createDocument())[0]!;
				const sections = new Proxy(
					blocks.map((block) => ({ ...defaults, type, endsAtBlockId: block.id })),
					{
						get(target, key, receiver) {
							if (typeof key === 'string' && /^\d+$/.test(key)) reads++;
							return Reflect.get(target, key, receiver);
						},
					},
				);
				const model = {
					...createDocument(),
					blocks,
					sections,
					evenAndOddHeaders: true,
				} as DocumentModel;
				const blankPageBefore = adaptDocumentModel(model).blankPageBefore!;
				reads = 0;
				// One page per section, as a layout pass hands them over.
				const pages: LayoutPageBox[] = [];
				for (let index = 0; index < count; index++) {
					blankPageBefore(pages, index);
					pages.push({ index, sectionIndex: index, pageInSection: 0 } as LayoutPageBox);
				}
				return reads;
			};
			// Renumbering every page at each section reads 5,050 sections for 100 of them, 80,200 for 400.
			for (const count of [100, 400]) expect(lookups(count)).toBeLessThanOrEqual(2 * count);
		},
	);
});
