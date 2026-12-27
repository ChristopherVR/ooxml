import { afterEach, expect, it, vi } from 'vitest';
import { measureBrowserText } from './text-layout';

// Chromium: "\uffe5\uff11" in Arial is 1.68 em wide on its own, each character 1 em. Visio 16 adds
// up the characters, so in a box for five of them the yen sign takes its digits to the next line.
vi.mock('../fonts/reference-measure', () => ({
	createReferenceTextMeasurer: () => ({
		referencePx: 100,
		widthPerPx: (text: string) => (text === '\uffe5\uff11' ? 1.68 : text.length),
	}),
}));

afterEach(() => vi.unstubAllGlobals());

it('adds up the advances of full-width characters', () => {
	vi.stubGlobal('CanvasRenderingContext2D', class {});
	vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({} as never);
	const run = { fontFamily: 'Arial', fontSize: 1, bold: false, italic: false } as never;
	expect(measureBrowserText('\uffe5\uff11', run)).toBe(2);
	vi.restoreAllMocks();
});
