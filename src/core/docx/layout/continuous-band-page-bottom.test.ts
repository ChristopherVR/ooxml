import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import { layoutSections } from './page-flow';
import type { LayoutPageGeometry, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';

// 20px lines on a 100px page without margins: five lines.
const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const page: LayoutPageGeometry = {
	widthPx: 400,
	heightPx: 100,
	marginTopPx: 0,
	marginRightPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
};
const para = (id: string, count: number): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: Array.from({ length: count }, (_, i) => `L${i}`).join('\n') }],
});

// Word 16, 01 / M-01: a continuous two-column section with a 2410 tw bottom margin starts on a page
// opened by a section with a 720 tw margin; its columns run down to the first section's footer.
it('fills the shared page down to the bottom of the section that opened it', () => {
	const result = layoutSections(
		{
			sections: [
				{ page, blocks: [para('before', 1)] },
				{ page: { ...page, marginBottomPx: 40 }, break: 'continuous', blocks: [para('after', 6)] },
			],
		},
		measurer,
	);
	const shared = result.pages[0]!.columns.flatMap((column) => column.blocks);
	const after = shared.find((box) => box.blockId === 'after');
	expect(after?.kind === 'paragraph' ? after.lines.length : 0).toBe(4);
	// The next page is the band's own: its margin applies there.
	expect(result.pages[1]).toMatchObject({ marginBottomPx: 40 });
});

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const twips = (value: number) => value / 15;

/**
 * A one-column section (720 tw bottom margin, a three-line footer 360 tw from the edge) opens a
 * page that a continuous two-column section (2410 tw bottom margin) shares, as in 01 and M-01.
 */
async function sharedFooterPages() {
	const lines = Array.from({ length: 160 }, (_, i) => `<w:p><w:r><w:t>Line ${i}</w:t></w:r></w:p>`);
	const margins = (bottom: number) =>
		`<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="${bottom}" w:left="1440" w:header="708" w:footer="360"/>`;
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/footer" Target="footer1.xml"/></Relationships>`,
	);
	zip.file(
		'word/footer1.xml',
		`<?xml version="1.0" encoding="UTF-8"?><w:ftr xmlns:w="${W}">${['F1', 'F2', 'F3'].map((text) => `<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`).join('')}</w:ftr>`,
	);
	zip.file(
		'word/document.xml',
		`<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>` +
			`<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rId1"/>${margins(720)}</w:sectPr></w:pPr><w:r><w:t>Opening</w:t></w:r></w:p>` +
			`${lines.join('')}<w:sectPr><w:type w:val="continuous"/>${margins(2410)}<w:cols w:num="2" w:space="708"/></w:sectPr>` +
			'</w:body></w:document>',
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocumentModel(model, measurer).pages;
}

it('runs a shared two-column band down to the footer of the section that opened its page', async () => {
	const pages = await sharedFooterPages();
	const first = pages[0]!;
	// The footer (three lines, 360 tw from the edge) needs more than the opening section's 720 tw
	// margin and less than the band's own 2410 tw: the page's body ends at its top.
	expect(first.marginBottomPx).toBeGreaterThan(twips(720) + 20);
	expect(first.marginBottomPx).toBeLessThan(twips(2410) - 20);
	// Box positions are measured from the top margin.
	const bodyBottom = (bottomMarginPx: number) =>
		first.heightPx - first.marginTopPx - bottomMarginPx;
	const bandColumns = first.columns.filter((column) =>
		column.blocks.some((box) => box.blockId !== first.columns[0]!.blocks[0]!.blockId),
	);
	expect(bandColumns.length).toBeGreaterThanOrEqual(2);
	for (const column of bandColumns) {
		const last = column.blocks.at(-1)!;
		if (last.kind !== 'paragraph') throw new Error('Expected a paragraph');
		const line = last.lines.at(-1)!;
		const textBottom = last.yPx + line.yPx + line.heightPx;
		// Its last line ends past the band's own 2410 tw margin, and the paragraph never runs into
		// the footer.
		expect(textBottom).toBeGreaterThan(bodyBottom(twips(2410)) + 10);
		expect(last.yPx + last.heightPx).toBeLessThanOrEqual(bodyBottom(first.marginBottomPx) + 1e-6);
	}
	// The band's next page is its own: its 2410 tw margin, larger than the footer, applies there.
	expect(pages[1]!.marginBottomPx).toBeCloseTo(twips(2410), 1);
});
