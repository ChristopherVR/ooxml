import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	createReferenceTextMeasurer,
	REFERENCE_FONT_PX,
	type ReferenceMeasureContext,
} from './reference-measure';

// Advances in 2048ths of the em; "tt" joins into one glyph 73 units narrower (Calibri-like).
const ADVANCE = 1000;
const LIGATURE_SAVING = 73;
const sizeOf = (font: string) => Number(/([\d.]+)px/u.exec(font)![1]);
const naturalWidth = (text: string, size: number, ligatures: boolean) =>
	((text.length * ADVANCE - (ligatures ? (text.match(/tt/g)?.length ?? 0) * LIGATURE_SAVING : 0)) *
		size) /
	2048;

interface Engine {
	/** The size a font is drawn at, from the size asked for. */
	drawnSize(size: number): number;
	/** Whether canvas `textRendering = 'optimizeSpeed'` drops ligatures. */
	speedDropsLigatures: boolean;
}
const chromium: Engine = {
	drawnSize: (size) => Math.floor(size * 100) / 100,
	speedDropsLigatures: true,
};
const firefox: Engine = { drawnSize: (size) => Math.min(size, 2000), speedDropsLigatures: false };

function context(engine: Engine): ReferenceMeasureContext & { measured: string[] } {
	const measured: string[] = [];
	const result = {
		font: '',
		fontKerning: 'auto',
		textRendering: 'auto',
		measured,
		measureText(text: string) {
			measured.push(text);
			const size = engine.drawnSize(sizeOf(result.font));
			const ligatures = !(engine.speedDropsLigatures && result.textRendering === 'optimizeSpeed');
			return { width: naturalWidth(text, size, ligatures) };
		},
	};
	return result;
}

/** A span lays text out like the engine, in 1/64 px units, honouring font-variant-ligatures. */
function mockSpans(engine: Engine) {
	vi.spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(function (
		this: HTMLElement,
	) {
		const size = engine.drawnSize(sizeOf(this.style.font));
		const off = /none|no-common-ligatures/.test(this.style.fontVariantLigatures);
		const width = Math.round(naturalWidth(this.textContent ?? '', size, !off) * 64) / 64;
		return { width, height: 0 } as DOMRect;
	});
}
afterEach(() => vi.restoreAllMocks());

const arial = (px: number) => `${px}px Arial`;

describe('reference-size measurement (#445)', () => {
	it('measures 11 pt at 14.6667 px where the browser draws 14.66 px', () => {
		const measurer = createReferenceTextMeasurer(context(chromium));
		const size = 44 / 3;
		// At its own size the browser measures 0.045% narrow.
		expect(naturalWidth('e', chromium.drawnSize(size), true)).not.toBeCloseTo(
			naturalWidth('e', size, true),
			4,
		);
		expect(measurer.widthPerPx('e', arial) * size).toBeCloseTo((ADVANCE * size) / 2048, 9);
		expect(measurer.referencePx).toBe(REFERENCE_FONT_PX);
	});

	it('divides by the 2000 px Firefox draws the reference size at', () => {
		const measurer = createReferenceTextMeasurer(context(firefox));
		expect(measurer.referencePx).toBe(2000);
		expect(measurer.widthPerPx('abc', arial, { ligatures: 'normal' }) * 12).toBeCloseTo(
			naturalWidth('abc', 12, true),
			9,
		);
	});

	it('measures chosen ligatures and small caps through a span at the reference size', () => {
		mockSpans(chromium);
		const canvas = context(chromium);
		const measurer = createReferenceTextMeasurer(canvas, document);
		const width = measurer.widthPerPx('attulit', arial, { ligatures: 'common-ligatures' });
		expect(width * 16).toBeCloseTo(naturalWidth('attulit', 16, true), 3);
		expect(canvas.measured).not.toContain('attulit');
	});
});

describe('measuring without ligatures (#444)', () => {
	it('uses the canvas where optimizeSpeed drops them (Chromium, WebKit)', () => {
		mockSpans(chromium);
		const canvas = context(chromium);
		const measurer = createReferenceTextMeasurer(canvas, document);
		expect(measurer.widthPerPx('mattis attulit', arial, { ligatures: 'none' }) * 16).toBeCloseTo(
			naturalWidth('mattis attulit', 16, false),
			9,
		);
		expect(canvas.measured).toContain('mattis attulit');
		// The browser default still joins them.
		expect(measurer.widthPerPx('mattis', arial) * 16).toBeCloseTo(
			naturalWidth('mattis', 16, true),
			9,
		);
	});

	it('falls back to a span where the canvas ignores optimizeSpeed (Firefox)', () => {
		mockSpans(firefox);
		const canvas = context(firefox);
		const measurer = createReferenceTextMeasurer(canvas, document);
		expect(measurer.widthPerPx('mattis attulit', arial, { ligatures: 'none' }) * 16).toBeCloseTo(
			naturalWidth('mattis attulit', 16, false),
			3,
		);
		expect(canvas.measured).not.toContain('mattis attulit');
	});
});
