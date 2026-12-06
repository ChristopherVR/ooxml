import { describe, expect, it } from 'vitest';
import { pageAnchorOf, pageTop, paragraphTopOnPage } from './page-anchor-plugin';

const page = { heightPx: 1056, marginTopPx: 96, marginBottomPx: 96 };

describe('page anchors on the editing surface', () => {
	it('finds the top of a drawing on its page from its frame, offset or alignment', () => {
		const anchor = pageAnchorOf({ wrap: 'none', relativeFromV: 'page', offsetYPx: 48 }, 100)!;
		expect(pageTop(anchor, page)).toBe(48);
		expect(pageTop({ ...anchor, from: 'margin' }, page)).toBe(144);
		expect(pageTop({ ...anchor, alignV: 'bottom' }, page)).toBe(956);
		expect(pageTop({ ...anchor, from: 'bottomMargin', alignV: 'center' }, page)).toBe(958);
		expect(pageAnchorOf({ wrap: 'none', relativeFromV: 'paragraph' }, 10)).toBeUndefined();
		expect(pageAnchorOf({ wrap: 'square', relativeFromV: 'page' }, 10)?.flow).toBe(true);
	});

	it('places a paragraph on the page the text has flowed onto, restarting after a page break', () => {
		// 864 px of text a page: 1000 px down the flow is 136 px into the second page.
		expect(paragraphTopOnPage(1000, [], page)).toBe(96 + 136);
		expect(paragraphTopOnPage(1000, [900], page)).toBe(96 + 100);
		expect(paragraphTopOnPage(50, [900], page)).toBe(146);
	});
});
