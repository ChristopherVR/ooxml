// @vitest-environment jsdom
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { renderWordArtSvg } from 'ooxml-core/drawingml';
import { resetGlyphEnvelopeMeasureCache } from './envelope-measure';
import { resetGlyphTraceCache } from './glyph-trace';
import { bendWordArtSvg } from './word-art-envelope';

const box = (preset: string, text = 'Sales') => {
	const holder = document.createElement('div');
	holder.innerHTML = renderWordArtSvg({
		id: 'w',
		style: { fill: '112233', warp: { preset, guides: [] } },
		lines: [text],
		width: 200,
		height: 80,
		fontPx: 40,
		insets: { left: 10, top: 5, right: 10, bottom: 5 },
	});
	return holder.querySelector('svg')!;
};

/** A canvas whose letters are all a solid block, so every glyph traces to a rectangle. */
function blockCanvas(): void {
	vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation((() => ({
		measureText: (text: string) => ({
			width: text.length * 20,
			actualBoundingBoxLeft: 0,
			actualBoundingBoxRight: 20,
			actualBoundingBoxAscent: 30,
			actualBoundingBoxDescent: 0,
		}),
		clearRect: () => undefined,
		fillText: () => undefined,
		getImageData: (_x: number, _y: number, w: number, h: number) => ({
			data: new Uint8ClampedArray(w * h * 4).fill(255),
		}),
	})) as never);
}

function noCanvas(): void {
	vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(null);
}

beforeEach(() => {
	resetGlyphEnvelopeMeasureCache();
	resetGlyphTraceCache();
});
afterEach(() => {
	vi.restoreAllMocks();
	resetGlyphEnvelopeMeasureCache();
	resetGlyphTraceCache();
});

it('keeps the letters on their path without glyph outlines, and for the arch transforms', () => {
	noCanvas();
	const wave = box('textWave1');
	expect(bendWordArtSvg(wave)).toBe(false);
	expect(wave.querySelector('textPath')?.textContent).toBe('Sales');
	expect(bendWordArtSvg(box('textArchUp'))).toBe(false);
});

it('draws the letters as one bent path and keeps their text', () => {
	blockCanvas();
	const wave = box('textWave1');
	expect(bendWordArtSvg(wave)).toBe(true);
	const paths = wave.querySelectorAll('g > path');
	expect(paths).toHaveLength(1);
	expect(paths[0]?.getAttribute('transform')).toBe('translate(10 5)');
	expect(paths[0]?.getAttribute('d')?.match(/M/g)?.length).toBeGreaterThanOrEqual(5);
	expect(wave.textContent).toBe('Sales');
	expect(wave.getAttribute('aria-label')).toBe('Sales');
	expect(bendWordArtSvg(wave)).toBe(false);
});

it('leaves very long text as it is', () => {
	blockCanvas();
	expect(bendWordArtSvg(box('textWave1', 'x'.repeat(3000)))).toBe(false);
});
