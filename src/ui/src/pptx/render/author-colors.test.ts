import { describe, expect, it } from 'vitest';

import { buildPrintHtmlDocument } from '../export/print-document';
import { buildPrintDocument } from '../export/svg-print';
import { authorColorsStyle } from './author-colors';
import { deviceStrokeStageStyle } from './device-pixel-stroke';
import { buildLayoutPreviewGeometry } from './layout-preview';
import { getSlideBackgroundStyle } from './slide-background';

describe('the colours of a slide in a forced colours mode', () => {
	it('are kept by every surface with a slide background, in a name setProperty accepts', () => {
		for (const slide of [undefined, { backgroundColor: '#123456' }]) {
			expect(getSlideBackgroundStyle(slide)).toMatchObject({ 'forced-color-adjust': 'none' });
		}
		expect(buildLayoutPreviewGeometry(undefined, 128, 72).background).toMatchObject({
			'forced-color-adjust': 'none',
		});
	});

	it('are kept by every scaled stage, a see-through one included', () => {
		expect(deviceStrokeStageStyle(0.5)).toMatchObject(authorColorsStyle);
	});

	it('are kept in the printed documents, which are paper', () => {
		const slides = buildPrintDocument(['<svg xmlns="http://www.w3.org/2000/svg"/>'], 960, 540);
		const pages = buildPrintHtmlDocument({
			title: 'Deck',
			bodyHtml: '<p>Page</p>',
			orientation: 'landscape',
			colorFilter: '',
			frameSlides: false,
		});
		for (const html of [slides, pages]) {
			expect(html).toMatch(/:root \{[^}]*forced-color-adjust: none;/u);
		}
	});
});
