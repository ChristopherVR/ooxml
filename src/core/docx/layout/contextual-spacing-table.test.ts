import { describe, expect, it } from 'vitest';
import { layoutSections } from './page-flow';
import type { LayoutBlock, LayoutParagraph, LayoutTable } from './input';
import type { TextMeasurer } from './measure';
import { twips } from '../index';
import { pxToTwips } from './units';

// 20px lines; spacing of 30px makes a suppressed space obvious.
const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const page = {
	widthPx: 400,
	heightPx: 400,
	marginTopPx: 0,
	marginRightPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
};
const para = (
	id: string,
	styleId: string,
	extra: Partial<LayoutParagraph> = {},
): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	styleId,
	runs: [{ text: id }],
	...extra,
});
const table = (styleId: string): LayoutTable => ({
	kind: 'table',
	id: 'table',
	rows: [{ cells: [{ widthPx: 200, paragraphs: [para('cell', styleId)] }] }],
});
const tops = (blocks: LayoutBlock[]) =>
	Object.fromEntries(
		layoutSections({ sections: [{ page, blocks }] }, measurer).pages[0]!.columns[0]!.blocks.map(
			(box) => [box.blockId, box.yPx],
		),
	);
const after30 = { contextualSpacing: true, spacingAfterTwips: twips(pxToTwips(30)) };
const before30 = { contextualSpacing: true, spacingBeforeTwips: twips(pxToTwips(30)) };

// Word 16, R-espacement-contextuel-tableau.docx: a Normal paragraph with contextual spacing keeps no
// space after it before a table whose first cell starts with a Normal paragraph (2462), keeps it
// before another style, and a paragraph after a table compares with the last cell's paragraph.
describe('contextual spacing beside a table', () => {
	it('drops the space after a paragraph whose table starts with a paragraph of its style', () => {
		expect(tops([para('before', 'Normal', after30), table('Normal')]).table).toBe(20);
	});

	it('keeps it when the first cell paragraph has another style', () => {
		expect(tops([para('before', 'Normal', after30), table('Other')]).table).toBe(50);
	});

	it('drops the space before a paragraph that follows a table ending with its style', () => {
		const result = tops([table('Normal'), para('after', 'Normal', before30)]);
		const control = tops([table('Other'), para('after', 'Normal', before30)]);
		expect(control.after! - result.after!).toBe(30);
	});
});
