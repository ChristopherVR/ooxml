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
const faceOf = (font: string, faces = FACES) =>
	Object.entries(faces).find(([name]) => font.includes(name))?.[1];
// Chromium draws a font at its size rounded down to 1/100 px (14.66 px for 11 pt) and joins "tt"
// into a glyph 73 units narrower than the two letters unless ligatures are turned off.
const drawnSize = (size: number) => Math.floor(size * 100) / 100;
const ADVANCE = 1000;
const widthAt = (text: string, size: number, ligatures: boolean) =>
	((text.length * ADVANCE - (ligatures ? (text.match(/tt/g)?.length ?? 0) * 73 : 0)) * size) / 2048;

afterEach(() => vi.restoreAllMocks());

function mockBrowser(faces = FACES) {
	vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(function () {
		const context = {
			font: '',
			fontKerning: 'auto',
			textRendering: 'auto',
			measureText: (text: string) => {
				const size = sizeOf(context.font);
				const face = faceOf(context.font, faces);
				return {
					width: widthAt(text, drawnSize(size), context.textRendering !== 'optimizeSpeed'),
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
		const face = faceOf(this.style.font, faces);
		const ligatures = !/none|no-common-ligatures/.test(this.style.fontVariantLigatures);
		return {
			height: face ? Math.round((size * face.line) / 2048) : 0,
			width: Math.round(widthAt(this.textContent ?? '', drawnSize(size), ligatures) * 64) / 64,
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

it('preserves Angsana New form advances when the browser lacks the face', () => {
	mockBrowser();
	const text = '.'.repeat(87);
	const font = { family: 'Angsana New', sizePx: 17.28 };
	expect(createCanvasMeasurer().widthOf(text, font)).toBeCloseTo(
		(87 * 676 * font.sizePx) / 4096,
		5,
	);
	expect(createCanvasMeasurer({ drawnWidths: true }).widthOf(text, font)).toBeCloseTo(
		widthAt(text, drawnSize(font.sizePx), false),
		6,
	);
});

it("measures a Symbol bullet at Symbol's width, not the face that draws its picture", () => {
	mockBrowser();
	const font = { family: 'Symbol', sizePx: 14.72 };
	// Word's PDFs: SymbolMT bullet 0.460 em, minus 0.549 em.
	expect(createCanvasMeasurer().widthOf('\u2022', font)).toBeCloseTo((942 / 2048) * 14.72, 6);
	expect(createCanvasMeasurer().widthOf('\u2212', font)).toBeCloseTo((1124 / 2048) * 14.72, 6);
	expect(createCanvasMeasurer({ drawnWidths: true }).widthOf('\u2022', font)).toBeCloseTo(
		widthAt('\u2022', drawnSize(font.sizePx), false),
		6,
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

	it('gives MS Gothic the 1.3 em line Word does, not its 1 em glyph box (R-msgothic-ligne)', () => {
		// 220 + 36 of 256 units in every table; Word adds 38 above and below (93.4 pt at 72 pt).
		mockBrowser({ ...FACES, 'MS Gothic': { ascent: 1760, descent: 288, line: 2048 } });
		const measurer = createCanvasMeasurer();
		const font = { family: 'MS Gothic', sizePx };
		expect(measurer.lineHeightOf(font)).toBeCloseTo((sizePx * 332) / 256, 2);
		expect(measurer.ascentOf?.(font)).toBeCloseTo((sizePx * 258) / 256, 2);
	});

	it.each([
		['Calibri', 'Calibri', undefined],
		// A font Word lacks is drawn with Calibri: the stand-in the browser has takes its baseline.
		['Marianne', 'Calibri', { familyClass: 'swiss' }],
		// So is one whose font table alternate names that face (M-104: altName Calibri, modern).
		['Marianne', 'Calibri', { familyClass: 'modern', alternate: 'Calibri' }],
		['Candara', 'Candara', undefined],
	] as const)(
		'keeps the Windows descent of %s (as %s) where the browser reads hhea metrics (M-104)',
		(family, face, fallback) => {
			// Chromium on Linux: Calibri's hhea ascender 1536 and descender 512 with a 452 unit gap.
			mockBrowser({ ...FACES, [face]: { ascent: 1536, descent: 512, line: 2500 } });
			const measurer = createCanvasMeasurer();
			const font = { family, sizePx, ...(fallback ? { fallback } : {}) };
			// The Office table keeps four decimals of the em.
			expect(measurer.ascentOf?.(font)).toBeCloseTo((sizePx * 1950) / 2048, 2);
			expect(measurer.lineHeightOf(font)).toBeCloseTo((sizePx * 2500) / 2048, 3);
		},
	);

	it('gives Corbel the Windows line Word does, not its shorter hhea line (2149)', () => {
		// Chromium on Linux: hhea 1523 + 525 with a 425 unit gap (2473), Windows 1950 + 550 (2500).
		mockBrowser({ ...FACES, Corbel: { ascent: 1523, descent: 525, line: 2473 } });
		const measurer = createCanvasMeasurer();
		const font = { family: 'Corbel', sizePx };
		expect(measurer.lineHeightOf(font)).toBeCloseTo((sizePx * 2500) / 2048, 2);
		expect(measurer.ascentOf?.(font)).toBeCloseTo((sizePx * 1950) / 2048, 2);
	});

	it('gives Segoe UI Emoji the Windows line Word does, not its hhea line 24% shorter (R-emoji-ligne)', () => {
		// Chromium on Linux: hhea 1491 + 431 with a 269 unit gap (2191), Windows 2210 + 514 (2724).
		mockBrowser({ ...FACES, 'Segoe UI Emoji': { ascent: 1491, descent: 431, line: 2191 } });
		const measurer = createCanvasMeasurer();
		const font = { family: 'Segoe UI Emoji', sizePx };
		expect(measurer.lineHeightOf(font)).toBeCloseTo((sizePx * 2724) / 2048, 2);
		expect(measurer.ascentOf?.(font)).toBeCloseTo((sizePx * 2210) / 2048, 2);
	});

	it('leaves a box far from both Segoe UI Emoji lines to the browser', () => {
		// Another emoji face drawn in its place (Noto Color Emoji: 1.17 em).
		mockBrowser({ ...FACES, 'Segoe UI Emoji': { ascent: 1950, descent: 446, line: 2396 } });
		const measurer = createCanvasMeasurer();
		const font = { family: 'Segoe UI Emoji', sizePx };
		expect(measurer.lineHeightOf(font)).toBeCloseTo((sizePx * 2396) / 2048, 2);
	});

	it('keeps the line of a font the browser has, whatever its alternate or Word default (52, 3270)', () => {
		// Word draws Roboto Light (font table alternate Times New Roman) and Source Sans Pro (a font
		// it is taken not to know, so Calibri's table) with the fonts themselves: their own lines,
		// on Roboto's Windows metrics (1946 + 512) where the browser reads hhea (1900 + 500).
		// Listed first: the mock measures the first face of the CSS stack it knows.
		mockBrowser({
			'Roboto Light': { ascent: 1900, descent: 500, line: 2400 },
			'Source Sans Pro': { ascent: 2015, descent: 559, line: 2574 },
			...FACES,
		});
		const measurer = createCanvasMeasurer();
		const roboto = { family: 'Roboto Light', sizePx, fallback: { alternate: 'Times New Roman' } };
		expect(measurer.lineHeightOf(roboto)).toBeCloseTo((sizePx * 2458) / 2048, 2);
		const source = {
			family: 'Source Sans Pro',
			sizePx,
			fallback: { familyClass: 'swiss' as const },
		};
		expect(measurer.lineHeightOf(source)).toBeCloseTo((sizePx * 2574) / 2048, 2);
	});

	it('leaves a font outside the Office table on the browser metrics', () => {
		mockBrowser({ ...FACES, 'Open Sans': { ascent: 1567, descent: 492, line: 2789 } });
		const measurer = createCanvasMeasurer();
		const font = { family: 'Open Sans', sizePx };
		expect(measurer.ascentOf?.(font)).toBeCloseTo((sizePx * (2789 - 492)) / 2048, 3);
	});

	it('splits the typographic gap of a USE_TYPO_METRICS font above and below the text', () => {
		mockBrowser();
		const measurer = createCanvasMeasurer();
		const font = { family: 'Gabriola', sizePx };
		expect(measurer.ascentOf?.(font)).toBeCloseTo((sizePx * (1400 + 1434 / 2)) / 2048, 3);
	});
});
