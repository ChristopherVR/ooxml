// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import {
	createDocument,
	signedTwips,
	twips,
	type DocumentModel,
	type InlineImage,
	type SectionProperties,
} from 'ooxml-core/docx';
import type { LayoutPageBox } from 'ooxml-core/docx/layout';
import printStyles from './styles/print.css?raw';
import { decoratePages } from './print-header-footer';
import { at } from './test-support';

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

function floating(partName: string, behindText: boolean): InlineImage {
	return {
		relId: partName,
		partName,
		contentType: 'image/png',
		widthPx: 200,
		heightPx: 60,
		anchored: true,
		placement: {
			wrap: 'none',
			relativeFrom: 'margin',
			relativeFromV: 'paragraph',
			offsetXPx: 0,
			offsetYPx: 0,
			...(behindText ? { behindText: true } : {}),
		},
	};
}

function headerModel(): DocumentModel {
	const section: SectionProperties = {
		endsAtBlockId: 'p1',
		type: 'nextPage',
		pageWidthTwips: twips(12240),
		pageHeightTwips: twips(15840),
		orientation: 'portrait',
		marginTopTwips: signedTwips(1440),
		marginRightTwips: twips(1440),
		marginBottomTwips: signedTwips(1440),
		marginLeftTwips: twips(1440),
		columns: { count: 1, equalWidth: true },
		headers: {
			default: {
				blocks: [
					{
						type: 'paragraph',
						id: 'h1',
						runs: [
							{ text: '', image: floating('word/media/behind.png', true) },
							{ text: '', image: floating('word/media/front.png', false) },
							{ text: 'TEXT ON TOP OF THE PICTURE' },
						],
					},
					{ type: 'paragraph', id: 'h2', runs: [{ text: 'Second line.' }] },
				],
			},
		},
	};
	return { ...createDocument(), sections: [section] };
}

describe('Print Layout header pictures behind text (#1087)', () => {
	it('paints a behindDoc header picture under the header text and a front one over it', () => {
		const sheet = document.createElement('div');
		sheet.className = 'dve-print-page';
		decoratePages(headerModel(), [page], [sheet], new Date(), (part) => `blob:${part}`);
		const header = sheet.querySelector<HTMLElement>(':scope > .dve-print-header')!;
		const floats = [...sheet.querySelectorAll<HTMLElement>(':scope > .dve-print-float')];
		const behind = floats.find((float) => float.classList.contains('dve-print-float-behind'))!;
		const front = floats.find((float) => !float.classList.contains('dve-print-float-behind'))!;
		expect(header.textContent).toContain('TEXT ON TOP OF THE PICTURE');
		expect([behind, front].every(Boolean)).toBe(true);

		const style = document.createElement('style');
		style.textContent = printStyles;
		document.head.append(style);
		document.body.append(sheet);
		try {
			// The behind picture (z-index 0) and the header (auto) share one stack level, where
			// tree order decides; the front picture is a level above both.
			expect(getComputedStyle(behind).zIndex).toBe('0');
			expect(['auto', '', '0']).toContain(getComputedStyle(header).zIndex);
			expect(getComputedStyle(front).zIndex).toBe('2');
		} finally {
			sheet.remove();
			style.remove();
		}
		const precedes = (a: Node, b: Node) =>
			Boolean(a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING);
		expect(precedes(behind, header)).toBe(true);
		expect(precedes(header, front)).toBe(true);
		expect(at(floats, 0)).toBe(behind);
	});
});
