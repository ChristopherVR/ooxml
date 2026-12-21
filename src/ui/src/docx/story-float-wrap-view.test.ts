// @vitest-environment jsdom
// In compatibility mode 15 a header or footer's text wraps around a floating picture, and the
// picture is drawn where the text makes room for it: from the top of its anchor paragraph in the
// laid story, a footer's story standing on the footer distance. Page 816 x 1056 px, distances 48 px.
import { describe, expect, it } from 'vitest';
import {
	createDocument,
	signedTwips,
	twips,
	type DocumentModel,
	type HeaderFooterContent,
	type InlineImage,
	type SectionProperties,
} from 'ooxml-core/docx';
import {
	createPageStories,
	type LayoutPageBox,
	type LayoutParagraphBox,
	type TextMeasurer,
} from 'ooxml-core/docx/layout';
import { createPageDecorator } from './print-header-footer';

const page: LayoutPageBox = {
	index: 0,
	sectionIndex: 0,
	pageInSection: 0,
	widthPx: 816,
	heightPx: 1056,
	marginTopPx: 96,
	marginRightPx: 96,
	marginBottomPx: 96,
	marginLeftPx: 96,
	columns: [],
};
const measurer: TextMeasurer = { widthOf: (text) => [...text].length * 5, lineHeightOf: () => 20 };
const words = Array.from({ length: 80 }, (_, i) => `w${i}`).join(' ');
const logo = (wrap: 'square' | 'topAndBottom'): InlineImage => ({
	relId: '',
	partName: '',
	contentType: '',
	widthPx: 144,
	heightPx: 58,
	anchored: true,
	placement: {
		wrap,
		relativeFrom: 'column',
		offsetXPx: 0,
		relativeFromV: 'paragraph',
		offsetYPx: 0,
	},
	shape: {
		preset: 'rect',
		fill: { kind: 'solid', color: { kind: 'srgb', value: 'C00000', transforms: [] } },
	},
});
function section(kind: 'header' | 'footer', story: HeaderFooterContent): SectionProperties {
	return {
		endsAtBlockId: 'p1',
		type: 'nextPage',
		pageWidthTwips: twips(12240),
		pageHeightTwips: twips(15840),
		orientation: 'portrait',
		marginTopTwips: signedTwips(2880),
		marginRightTwips: twips(1440),
		marginBottomTwips: signedTwips(2880),
		marginLeftTwips: twips(1440),
		headerDistanceTwips: twips(720),
		footerDistanceTwips: twips(720),
		columns: { count: 1, equalWidth: true },
		...(kind === 'header' ? { headers: { default: story } } : { footers: { default: story } }),
	};
}

/** Decorates one page whose story's second paragraph holds the logo and the words, in mode 15. */
function decorate(kind: 'header' | 'footer', wrap: 'square' | 'topAndBottom') {
	const story: HeaderFooterContent = {
		blocks: [
			{ type: 'paragraph', id: 's1', runs: [{ text: 'first' }] },
			{ type: 'paragraph', id: 's2', runs: [{ text: '', image: logo(wrap) }, { text: words }] },
		],
	};
	const model: DocumentModel = {
		...createDocument(),
		compatibilityMode: 15,
		sections: [section(kind, story)],
	};
	const sheet = document.createElement('div');
	createPageDecorator(model, [page], new Date(), undefined, 'all', measurer)(sheet, 0);
	const placed = createPageStories(model, [page], measurer)(0).find((each) => each.kind === kind)!;
	const anchor = placed.blocks[1] as LayoutParagraphBox;
	const storyTop = placed.y;
	const [float] = [...sheet.querySelectorAll<HTMLElement>(':scope > .dve-print-float')];
	return { anchor, storyTop, float: float! };
}

describe('a header or footer float is drawn where its wrapped text makes room', () => {
	for (const kind of ['header', 'footer'] as const) {
		it(`draws a square-wrapped ${kind} logo beside the lines it indents, in a later paragraph`, () => {
			const { anchor, storyTop, float } = decorate(kind, 'square');
			expect(anchor.yPx).toBeGreaterThan(0);
			expect(anchor.lines[0]!.fragments[0]!.xPx).toBeGreaterThanOrEqual(144);
			expect(parseFloat(float.style.top)).toBeCloseTo(storyTop + anchor.yPx, 2);
		});

		it(`draws a top-and-bottom ${kind} logo above the text it pushes down`, () => {
			const { anchor, storyTop, float } = decorate(kind, 'topAndBottom');
			expect(anchor.lines[0]!.yPx).toBeGreaterThanOrEqual(58);
			expect(parseFloat(float.style.top)).toBeCloseTo(storyTop + anchor.yPx, 2);
		});
	}
});
