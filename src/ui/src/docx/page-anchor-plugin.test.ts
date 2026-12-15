import { describe, expect, it } from 'vitest';
import { floatTopOnPage } from 'ooxml-core/docx/layout';
import { pageAnchorOf, paragraphTopOnPage } from './page-anchor-plugin';

const page = { heightPx: 1056, marginTopPx: 96, marginBottomPx: 96 };

describe('page anchors on the editing surface', () => {
	it('finds the top of a drawing on its page from its frame, offset or alignment', () => {
		const anchor = pageAnchorOf({ wrap: 'none', relativeFromV: 'page', offsetYPx: 48 }, 100)!;
		const paragraph = { start: 160, size: 250 };
		expect(floatTopOnPage(anchor, page, paragraph)).toBe(48);
		expect(floatTopOnPage({ ...anchor, relativeFromV: 'margin' }, page, paragraph)).toBe(144);
		expect(floatTopOnPage({ ...anchor, alignV: 'bottom' }, page, paragraph)).toBe(956);
		expect(
			floatTopOnPage(
				{ ...anchor, relativeFromV: 'bottomMargin', alignV: 'center' },
				page,
				paragraph,
			),
		).toBe(958);
		expect(pageAnchorOf({ wrap: 'none', relativeFromV: 'paragraph' }, 10)).toBeUndefined();
		expect(pageAnchorOf({ wrap: 'square', relativeFromV: 'page' }, 10)?.flow).toBe(true);
	});

	it('uses the same reference frames and effect bounds as the printed drawing', () => {
		const paragraph = { start: 160, size: 250 };
		const line = { start: 180, size: 24 };
		const aligned = pageAnchorOf(
			{
				wrap: 'none',
				relativeFromV: 'paragraph',
				alignV: 'center',
				effectExtentPx: { left: 0, right: 0, top: 2, bottom: 6 },
			},
			80,
		)!;
		expect(floatTopOnPage(aligned, page, paragraph)).toBe(243);
		expect(
			floatTopOnPage(
				{ ...aligned, relativeFromV: 'line', alignV: 'bottom' },
				page,
				paragraph,
				line,
			),
		).toBe(118);
		expect(floatTopOnPage({ ...aligned, relativeFromV: 'insideMargin' }, page, paragraph)).toBe(6);
		expect(floatTopOnPage({ ...aligned, relativeFromV: 'outsideMargin' }, page, paragraph)).toBe(
			966,
		);
		const percent = pageAnchorOf(
			{ wrap: 'square', relativeFromV: 'margin', offsetYPercent: 25 },
			30,
		)!;
		expect(floatTopOnPage(percent, page, paragraph)).toBe(312);
	});

	it('places a paragraph on the page the text has flowed onto, restarting after a page break', () => {
		// 864 px of text a page: 1000 px down the flow is 136 px into the second page.
		expect(paragraphTopOnPage(1000, [], page)).toBe(96 + 136);
		expect(paragraphTopOnPage(1000, [900], page)).toBe(96 + 100);
		expect(paragraphTopOnPage(50, [900], page)).toBe(146);
	});
});
