import { describe, expect, it, vi } from 'vitest';
import {
	buildVectorPdf,
	drawSvgTextLayer,
	parseSvgMarkup,
	pdfAPageIssues,
	PdfFontSet,
	PdfVectorPage,
} from './index';

async function layer(body: string) {
	const svg = await parseSvgMarkup(`<svg xmlns="http://www.w3.org/2000/svg">${body}</svg>`);
	const fonts = new PdfFontSet([]);
	const page = new PdfVectorPage(288, 288);
	await drawSvgTextLayer(page, svg!, fonts);
	return { page, toUnicode: fonts.textLayer.build().toUnicode };
}

describe('the invisible text layer of a page SVG', () => {
	it('writes characters no font has as invisible text where the page shows them', async () => {
		const { page, toUnicode } = await layer(
			`<g transform="translate(1 2)"><text font-size="0.2"><tspan x="0.5" y="1">中文 − ok</tspan></text></g>`,
		);
		expect(page.content).toContain('72 0 0 -72 72 144 cm');
		expect(page.content).toMatch(/BT \/E0 0\.2 Tf 1 0 0 -1 0\.5 1 Tm .*3 Tr .* TJ ET/);
		for (const code of ['4e2d', '6587', '2212', '006f'])
			expect(toUnicode.toLowerCase()).toContain(`<${code}>`);
		// Only the glyphless font is used, so the page keeps to PDF/A.
		expect(page.fonts.size).toBe(0);
		expect(pdfAPageIssues(page)).toEqual([]);
		expect(new TextDecoder('latin1').decode(buildVectorPdf([page]))).toContain('TextLayer');
	});

	it('stretches the text to the width the picture shows it in', async () => {
		const { page } = await layer(
			`<text x="0" y="1" font-size="1" lengthAdjust="spacingAndGlyphs" textLength="3">ab</text>`,
		);
		// Two characters of half an em take 1 unit of their own; the page gives them 3.
		expect(page.content).toContain(' 300 Tz');
	});

	it('leaves out hidden shapes and the copies that effects draw', async () => {
		const text = '<text x="0" y="1">copy</text>';
		const { page } = await layer(
			`<defs><g>${text}</g></defs><g display="none">${text}</g><g aria-hidden="true">${text}</g>`,
		);
		expect(page.content).toBe('');
	});

	it('maps a nested viewport and does not nest graphics states with the drawing', async () => {
		const depth = 40;
		const { page } = await layer(
			`${'<g transform="translate(0.1 0)">'.repeat(depth)}<svg x="1" y="1" width="2" height="2" viewBox="0 0 20 20"><text x="1" y="1" font-size="2">deep</text></svg>${'</g>'.repeat(depth)}`,
		);
		expect(page.content).toContain('7.2 0 0 -7.2 360 216 cm');
		expect(pdfAPageIssues(page)).toEqual([]);
	});

	it('writes right-to-left words in the order they are drawn', async () => {
		const spy = vi.spyOn(PdfVectorPage.prototype, 'embeddedText');
		try {
			await layer('<text x="0" y="1">ab \u05D0\u05D1\u05D2 12</text>');
			expect(spy.mock.calls.map((call) => call[4]).join('')).toBe('ab 12 \u05D2\u05D1\u05D0');
			// Every piece starts where the one before it ends.
			const starts = spy.mock.calls.map((call) => call[2]);
			expect(starts).toEqual([...starts].sort((a, b) => a - b));
		} finally {
			spy.mockRestore();
		}
	});

	it('writes no character that PDF/A does not let a font map to', async () => {
		const { page, toUnicode } = await layer('<text x="0" y="1">\uFEFFa</text>');
		expect(page.content).toContain('<0001>');
		expect(toUnicode.toLowerCase()).not.toContain('feff');
	});
});
