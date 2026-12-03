import { afterEach, describe, expect, it, vi } from 'vitest';
import { createCanvasMeasurer } from './canvas-measurer';

// Per family, in 2048ths of the em: the ascender and descender canvas reports (the Windows metrics,
// or the typographic ones for a font with USE_TYPO_METRICS) and the CSS normal line height, which
// adds the font's line gap. The browser reports each in whole pixels at the size it is asked for.
const FACES: Record<string, { ascent: number; descent: number; line: number }> = {
	// hhea 2511, OS/2 win 1989 + 451: 71 units of leading.
	'Century Gothic': { ascent: 1989, descent: 451, line: 2511 },
	// hhea 1825 + 443 + 87 line gap, win 1825 + 443: 87 units of leading.
	'Times New Roman': { ascent: 1825, descent: 443, line: 2355 },
	// hhea 1854 + 434 + 67 line gap, win 1854 + 434: 67 units of leading.
	Arial: { ascent: 1854, descent: 434, line: 2355 },
	// Win 1950 + 550 cover the hhea line gap: no leading.
	Calibri: { ascent: 1950, descent: 550, line: 2500 },
	// USE_TYPO_METRICS: typo 1400 + 648 with a 1434 unit (0.7 em) typographic gap.
	Gabriola: { ascent: 1400, descent: 648, line: 3482 },
};

const sizeOf = (font: string) => Number(/([\d.]+)px/u.exec(font)?.[1] ?? NaN);
const faceOf = (font: string) => Object.entries(FACES).find(([name]) => font.includes(name))?.[1];
// Chromium draws a font at its size rounded down to 1/100 px (14.66 px for 11 pt) and joins "tt"
// into a glyph 73 units narrower than the two letters unless ligatures are turned off.
const drawnSize = (size: number) => Math.floor(size * 100) / 100;
const ADVANCE = 1000;
const widthAt = (text: string, size: number, ligatures: boolean) =>
	((text.length * ADVANCE - (ligatures ? (text.match(/tt/g)?.length ?? 0) * 73 : 0)) * size) / 2048;

afterEach(() => vi.restoreAllMocks());

function mockBrowser() {
	vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(function () {
		const context = {
			font: '',
			fontKerning: 'auto',
			textRendering: 'auto',
			measureText: (text: string) => {
				const size = sizeOf(context.font);
				const face = faceOf(context.font);
				return {
					width:
						widthAt(text, drawnSize(size), context.textRendering !== 'optimizeSpeed') *
						(size === 72 && face ? 1.03 : 1),
					...(face && {
						fontBoundingBoxAscent: Math.round((size * face.ascent) / 2048),
						fontBoundingBoxDescent: Math.round((size * face.descent) / 2048),
					}),
				};
			},
		};
		return context as unknown as CanvasRenderingContext2D;
	} as never);
	vi.spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(function (
		this: HTMLElement,
	) {
		const size = sizeOf(this.style.font);
		const face = faceOf(this.style.font);
		const ligatures = !/none|no-common-ligatures/.test(this.style.fontVariantLigatures);
		const text = this.textContent ?? '';
		const devanagari = /\p{Script=Devanagari}/u;
		if (
			this.style.verticalAlign === 'baseline' &&
			devanagari.test(this.parentElement?.textContent ?? '')
		)
			return { top: 2210, height: 0 } as DOMRect;
		return {
			top: 0,
			height: face ? Math.round((size * (devanagari.test(text) ? 2724 : face.line)) / 2048) : 0,
			width: Math.round(widthAt(text, drawnSize(size), ligatures) * 64) / 64,
		} as DOMRect;
	});
}

it('measures 11 pt text at 14.6667 px, not the 14.66 px the browser draws (#445)', () => {
	mockBrowser();
	const measurer = createCanvasMeasurer();
	const sizePx = 44 / 3;
	const text = 'Lorem ipsum';
	expect(measurer.widthOf(text, { family: 'Arial', sizePx })).toBeCloseTo(
		widthAt(text, sizePx, false),
		6,
	);
	// The chosen-ligature span measures at the reference size too.
	expect(measurer.widthOf(text, { family: 'Arial', sizePx, ligatures: 'standard' })).toBeCloseTo(
		widthAt(text, sizePx, true),
		3,
	);
});

it('measures at the drawn size for spans the browser lays out itself', () => {
	mockBrowser();
	const measurer = createCanvasMeasurer({ drawnWidths: true });
	const sizePx = 44 / 3;
	const text = 'Lorem ipsum';
	// The browser's own width at 14.66 px, which DOM text it draws takes, not Word's exact one.
	expect(measurer.widthOf(text, { family: 'Arial', sizePx })).toBeCloseTo(
		widthAt(text, drawnSize(sizePx), false),
		6,
	);
	expect(measurer.widthOf(text, { family: 'Arial', sizePx })).not.toBeCloseTo(
		widthAt(text, sizePx, false),
		3,
	);
});

it('measures a run without w14:ligatures without ligatures, as Word draws it (#444)', () => {
	mockBrowser();
	const measurer = createCanvasMeasurer();
	const text = 'mattis attulit';
	const font = { family: 'Calibri', sizePx: 16 };
	expect(measurer.widthOf(text, font)).toBeCloseTo(widthAt(text, 16, false), 6);
	expect(measurer.widthOf(text, { ...font, ligatures: 'none' })).toBeCloseTo(
		widthAt(text, 16, false),
		6,
	);
	expect(measurer.widthOf(text, { ...font, ligatures: 'standard' })).toBeCloseTo(
		widthAt(text, 16, true),
		3,
	);
});

it('measures small caps as capitals, the lowercase ones at 0.8 of the size on a half point (#450)', () => {
	mockBrowser();
	const measurer = createCanvasMeasurer();
	const font = { family: 'Arial', sizePx: 44 / 3 };
	// "Ab cd": A at 11 pt, "B CD" at 9 pt (not the 8.8 pt of a plain 0.8, nor the browser's own
	// small caps).
	const expected = widthAt('A', 44 / 3, false) + widthAt('B CD', 12, false);
	expect(measurer.widthOf('Ab cd', { ...font, smallCaps: true })).toBeCloseTo(expected, 6);
	expect(measurer.widthOf('Ab cd', font)).toBeCloseTo(widthAt('Ab cd', 44 / 3, false), 6);
	// The spans the browser lays out itself (the editing view) are measured the same way.
	const drawn = createCanvasMeasurer({ drawnWidths: true });
	expect(drawn.widthOf('Ab cd', { ...font, smallCaps: true })).toBeCloseTo(
		widthAt('A', drawnSize(44 / 3), false) + widthAt('B CD', 12, false),
		6,
	);
});

it('measures line heights without whole-pixel rounding (#383)', () => {
	mockBrowser();
	const font = { family: 'Century Gothic', sizePx: 40 / 3 };
	const measurer = createCanvasMeasurer();
	// Word's 10 pt Century Gothic line is 12.26 pt.
	expect((measurer.lineHeightOf(font) * 3) / 4).toBeCloseTo(12.26, 2);
	expect(measurer.ascentOf?.(font)).toBeCloseTo((40 / 3) * ((1989 + 71) / 2048), 3);
});

it('uses the Devanagari fallback line box and baseline when Arial is requested', () => {
	mockBrowser();
	const font = { family: 'Arial', sizePx: 44 / 3 };
	const measurer = createCanvasMeasurer();
	expect(measurer.lineHeightOf(font, 'करियर')).toBeCloseTo((font.sizePx * 2724) / 2048, 6);
	expect(measurer.ascentOf?.(font, 'करियर')).toBeCloseTo((font.sizePx * 2210) / 2048, 6);
	expect(measurer.lineHeightOf(font, 'Career')).toBeCloseTo((font.sizePx * 2355) / 2048, 6);
	const missing = { ...font, family: 'Kokila' };
	expect(measurer.lineHeightOf(missing, 'करियर')).toBe(measurer.lineHeightOf(missing));
});

describe('where the line gap goes (#382)', () => {
	const sizePx = 96;
	it.each([
		['Times New Roman', 87],
		['Arial', 67],
	])('puts all of %s leading above the ascent, as Word does', (family, leading) => {
		mockBrowser();
		const measurer = createCanvasMeasurer();
		const face = FACES[family]!;
		const font = { family, sizePx };
		expect(measurer.ascentOf?.(font)).toBeCloseTo((sizePx * (face.ascent + leading)) / 2048, 3);
		// The line height is the browser's, leading included; only the baseline moves.
		expect(measurer.lineHeightOf(font)).toBeCloseTo((sizePx * face.line) / 2048, 3);
	});

	it('leaves a font without leading where it was', () => {
		mockBrowser();
		const measurer = createCanvasMeasurer();
		const font = { family: 'Calibri', sizePx };
		expect(measurer.ascentOf?.(font)).toBeCloseTo((sizePx * 1950) / 2048, 3);
		expect(measurer.lineHeightOf(font)).toBeCloseTo((sizePx * 2500) / 2048, 3);
	});

	it('uses the line metrics Word applies to MS Gothic', () => {
		mockBrowser();
		const measurer = createCanvasMeasurer();
		const font = { family: 'MS Gothic', sizePx: 16 };
		expect(Math.abs(measurer.ascentOf!(font) * 0.75 - 12.14)).toBeLessThan(0.12);
		expect(measurer.lineHeightOf(font)).toBeCloseTo(15.56 / 0.75, 2);
	});

	it('splits the typographic gap of a USE_TYPO_METRICS font above and below the text', () => {
		mockBrowser();
		const measurer = createCanvasMeasurer();
		const font = { family: 'Gabriola', sizePx };
		expect(measurer.ascentOf?.(font)).toBeCloseTo((sizePx * (1400 + 1434 / 2)) / 2048, 3);
	});
});
