import { describe, expect, it } from 'vitest';
import { layoutDocument, layoutDocumentModel } from './layout';
import { loadDocx } from '../index';
import { packProbe } from '../word-spacing-docs';
import type { LayoutParagraph } from './input';

const measurer = { widthOf: (text: string) => text.length * 10, lineHeightOf: () => 20 };
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};

/** `T`, then a page break and `Z`, with a 200px top-and-bottom object before or after the break. */
function lineTops(sourceOffset: number) {
	const paragraph: LayoutParagraph = {
		kind: 'paragraph',
		id: 'p',
		runs: [{ text: 'T', breakAfter: 'page' }, { text: '', sourceLength: 1 }, { text: 'Z' }],
		floats: [
			{
				index: 0,
				sourceOffset,
				partName: 'word/media/a.png',
				contentType: 'image/png',
				widthPx: 100,
				heightPx: 200,
				offsetXPx: 0,
				offsetYPx: 0,
				relativeFromV: 'paragraph',
				wrap: 'topAndBottom',
			},
		],
	};
	const { pages } = layoutDocument({ sections: [{ page, blocks: [paragraph] }] }, measurer);
	return pages.map((sheet) =>
		sheet.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'paragraph' ? block.lines.map((line) => block.yPx + line.yPx) : [],
			),
		),
	);
}

// Word 16.0.20625: an object belongs to the page of the text it is anchored in, and only the lines
// of that page make room for it.
describe('objects on either side of a page break in one paragraph', () => {
	it('clear only the lines on their own page', () => {
		const [before, after] = [lineTops(0), lineTops(2)];
		expect(before).toHaveLength(2);
		expect(before[0]![0]).toBeGreaterThanOrEqual(200);
		expect(before[1]).toEqual([0]);
		expect(after).toHaveLength(2);
		expect(after[0]).toEqual([0]);
		expect(after[1]![0]).toBeGreaterThanOrEqual(200);
	});
});

describe('the mark of a continuous section break under a table', () => {
	const paragraph = (text: string, properties = '') =>
		`<w:p><w:pPr>${properties}<w:spacing w:before="0" w:after="0"/></w:pPr>${text ? `<w:r><w:t>${text}</w:t></w:r>` : ''}</w:p>`;
	const size =
		'<w:pgSz w:w="7500" w:h="7500"/><w:pgMar w:top="750" w:right="750" w:bottom="750" w:left="750"/>';
	const body =
		`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>${paragraph('Cell')}</w:tc></w:tr></w:tbl>` +
		paragraph('', `<w:sectPr>${size}</w:sectPr>`) +
		paragraph('After');
	const section = `<w:sectPr><w:type w:val="continuous"/>${size}</w:sectPr>`;

	// Word 16.0.20625, 384 documents: no line before mode 15, one line from mode 15.
	it.each([
		{ mode: 12, lines: 0 },
		{ mode: 14, lines: 0 },
		{ mode: 15, lines: 1 },
	])('takes $lines lines in compatibility mode $mode', async ({ mode, lines }) => {
		const { model } = await loadDocx(await packProbe(body, section, mode, false));
		const { pages } = layoutDocumentModel(model, measurer);
		expect(pages).toHaveLength(1);
		const blocks = pages[0]!.columns.flatMap((column) => column.blocks);
		const table = blocks.find((block) => block.kind === 'table')!;
		const after = blocks.at(-1)!;
		expect(after.yPx - table.yPx - table.heightPx).toBeCloseTo(lines * 20, 5);
	});
});
