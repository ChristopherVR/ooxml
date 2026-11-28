import { Font, Glyph, Path } from 'opentype.js';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { FONT_SET_CHANGE_EVENT } from '../../fonts/host-fonts';
import { collectFontFaceCss } from './foreign-object-font-embed';
import { collectHostFontFaceCss } from './host-font-face-css';
import {
	createPptxHostFonts,
	mergeHostFontFamilies,
	waitForHostFonts,
} from './host-fonts-controller';
import { preloadOpenTypeFontParser } from './text-warp-opentype-parser';
import { createGlyphOutlineLookup, GlyphOutlineFontCache } from './text-warp-outline-font-cache';

/** A stub `FontFace` that loads at once. */
class StubFace {
	status = 'unloaded';
	constructor(
		readonly family: string,
		readonly source: unknown,
		readonly descriptors: FontFaceDescriptors = {},
	) {}
	load(): Promise<this> {
		this.status = 'loaded';
		return Promise.resolve(this);
	}
}

/** A stub `FontFaceSet` that records faces and dispatches events like the real one. */
function stubSet() {
	const faces = new Set<unknown>();
	const events = new EventTarget();
	const set = {
		add: vi.fn((face: unknown) => faces.add(face)),
		delete: vi.fn((face: unknown) => faces.delete(face)),
		has: (face: unknown) => faces.has(face),
		addEventListener: events.addEventListener.bind(events),
		removeEventListener: events.removeEventListener.bind(events),
		dispatchEvent: events.dispatchEvent.bind(events),
	};
	return { faces, set: set as unknown as FontFaceSet, spy: set };
}

/** A real font file whose 'A' is a rectangle `width` units wide (so two files draw differently). */
function rectangleFont(width: number): Uint8Array {
	const path = new Path();
	path.moveTo(100, 0);
	path.lineTo(100, 700);
	path.lineTo(100 + width, 700);
	path.lineTo(100 + width, 0);
	path.close();
	const font = new Font({
		familyName: 'Brand',
		styleName: 'Regular',
		unitsPerEm: 1000,
		ascender: 800,
		descender: -200,
		glyphs: [
			new Glyph({ name: '.notdef', unicode: 0, advanceWidth: 650, path: new Path() }),
			new Glyph({ name: 'A', unicode: 65, advanceWidth: 650, path }),
		],
	});
	return new Uint8Array(font.toArrayBuffer());
}

/** The first bytes of a TrueType file, enough for `detectFontFormat`. */
const ttf = () => new Uint8Array([0, 1, 0, 0, 1, 2, 3]);

afterEach(() => {
	vi.unstubAllGlobals();
	vi.restoreAllMocks();
});

describe('createPptxHostFonts', () => {
	it('registers the fonts, drops the measurement caches and reports the families', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { faces, set } = stubSet();
		const onChange = vi.fn();
		const registerFontBytes = vi.fn(() => true);
		const fonts = createPptxHostFonts({
			target: set,
			outlineCache: { registerFontBytes },
			onChange,
		});
		const result = await fonts.update([
			{ family: 'Brand', data: ttf() },
			{ family: 'Hosted', src: 'https://fonts.example.test/hosted.woff2', format: 'woff2' },
		]);
		expect(result.changed).toBe(true);
		expect(faces.size).toBe(2);
		expect(onChange).toHaveBeenCalledWith(['Brand', 'Hosted']);
		expect(fonts.families).toStrictEqual(['Brand', 'Hosted']);
		await vi.waitFor(() =>
			expect(registerFontBytes).toHaveBeenCalledWith('Brand', false, false, expect.any(Uint8Array)),
		);
		fonts.dispose();
	});

	it('ignores an equal list and removes replaced faces on change and dispose', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { faces, set, spy } = stubSet();
		const onChange = vi.fn();
		const fonts = createPptxHostFonts({ target: set, onChange });
		const data = ttf();
		await fonts.update([{ family: 'Brand', data }]);
		const first = [...faces][0];
		// A framework re-render passes a new array of the same entries.
		await fonts.update([{ family: 'Brand', data }]);
		expect(onChange).toHaveBeenCalledTimes(1);
		expect(spy.add).toHaveBeenCalledTimes(1);

		await fonts.update([{ family: 'Other', data: ttf() }]);
		expect(spy.delete).toHaveBeenCalledWith(first);
		expect(faces.size).toBe(1);
		expect(onChange).toHaveBeenLastCalledWith(['Other']);

		fonts.dispose();
		expect(faces.size).toBe(0);
		// Disposed: nothing registers any more.
		await fonts.update([{ family: 'Late', data: ttf() }]);
		expect(faces.size).toBe(0);
	});

	it('announces a change on the set, which resets the caches before the next render', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { set } = stubSet();
		const heard = vi.fn();
		set.addEventListener(FONT_SET_CHANGE_EVENT, heard);
		const fonts = createPptxHostFonts({ target: set });
		await fonts.update([{ family: 'Brand', data: ttf() }]);
		expect(heard).toHaveBeenCalled();
		fonts.dispose();
	});

	it('gives exports and print the loaded fonts as @font-face rules until disposed', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { set } = stubSet();
		const fonts = createPptxHostFonts({ target: set });
		await fonts.update([
			{ family: 'Brand', data: ttf(), bold: true },
			{ family: 'Hosted', src: 'blob:https://app.test/0f1e', format: 'woff2', style: 'italic' },
		]);
		const css = collectHostFontFaceCss();
		expect(css).toContain('font-family: "Brand"');
		expect(css).toContain('src: url("data:font/ttf;base64,AAEAAAECAw==") format("truetype")');
		expect(css).toContain('font-weight: 700');
		expect(css).toContain('url("blob:https://app.test/0f1e") format("woff2")');
		expect(css).toContain('font-style: italic');
		// The foreignObject raster export embeds them with the page's own font styles.
		const doc = { querySelectorAll: () => [] as { textContent: string | null }[] };
		expect(collectFontFaceCss(doc)).toBe(css);
		fonts.dispose();
		expect(collectHostFontFaceCss()).toBe('');
	});

	it('hands the PDF export the byte entries', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { set } = stubSet();
		const fonts = createPptxHostFonts({ target: set });
		const data = ttf();
		await fonts.update([
			{ family: 'Brand', data, italic: true },
			{ family: 'Remote', src: 'https://fonts.example.test/remote.woff2' },
		]);
		expect(await fonts.pdfFonts()).toStrictEqual([{ family: 'Brand', data, italic: true }]);
		fonts.dispose();
	});
});

describe('createPptxHostFonts and the WordArt outline cache', () => {
	beforeAll(() => preloadOpenTypeFontParser());

	it('drops a removed face and picks up a new one, and repaints the glyphs', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { set } = stubSet();
		const cache = new GlyphOutlineFontCache();
		const repaint = vi.fn();
		cache.subscribe(repaint);
		// No canvas here, so a glyph without a font file has no outline at all.
		const outline = () =>
			JSON.stringify(
				createGlyphOutlineLookup(cache)('A', { fontFamily: 'Brand', fontSizePx: 1000 }, 0, 0),
			);
		const fonts = createPptxHostFonts({ target: set, outlineCache: cache });
		const settle = async () => {
			await fonts.ready;
			await vi.waitFor(() => expect(repaint).toHaveBeenCalled());
			repaint.mockClear();
		};

		await fonts.update([{ family: 'Brand', data: rectangleFont(200) }]);
		await vi.waitFor(() => expect(cache.get('Brand', false, false)).toBeDefined());
		const narrow = outline();
		expect(narrow).toContain('"x":300');
		repaint.mockClear();

		await fonts.update(null);
		await settle();
		expect(cache.get('Brand', false, false)).toBeUndefined();
		expect(outline()).toBe(undefined);

		await fonts.update([{ family: 'Brand', data: rectangleFont(400) }]);
		await settle();
		expect(outline()).toContain('"x":500');

		// Replacing a file with another for the same face repaints with the new outline.
		await fonts.update([{ family: 'Brand', data: rectangleFont(200) }]);
		await settle();
		expect(outline()).toBe(narrow);

		fonts.dispose();
		await vi.waitFor(() => expect(repaint).toHaveBeenCalled());
		expect(cache.get('Brand', false, false)).toBeUndefined();
	});

	it('keeps a file two viewers share until the last of them lets it go', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const cache = new GlyphOutlineFontCache();
		const data = rectangleFont(200);
		const first = createPptxHostFonts({ target: stubSet().set, outlineCache: cache });
		const second = createPptxHostFonts({ target: stubSet().set, outlineCache: cache });
		await first.update([{ family: 'Brand', data }]);
		await second.update([{ family: 'Brand', data: data.slice() }]);
		await vi.waitFor(() => expect(cache.get('Brand', false, false)).toBeDefined());
		// Let both outline syncs finish before the first viewer goes.
		await new Promise((resolve) => setTimeout(resolve, 0));

		first.dispose();
		expect(cache.get('Brand', false, false)).toBeDefined();
		second.dispose();
		expect(cache.get('Brand', false, false)).toBeUndefined();
	});
});

describe('waitForHostFonts', () => {
	it('waits for the fonts, and no longer than the limit', async () => {
		await expect(waitForHostFonts(null)).resolves.toBeUndefined();
		let settle: () => void = () => undefined;
		const ready = new Promise<void>((resolve) => {
			settle = resolve;
		});
		let done = false;
		const wait = waitForHostFonts({ ready }, 10_000).then(() => {
			done = true;
		});
		await Promise.resolve();
		expect(done).toBe(false);
		settle();
		await wait;
		expect(done).toBe(true);

		vi.useFakeTimers();
		try {
			const hung = waitForHostFonts({ ready: new Promise(() => undefined) }, 50);
			await vi.advanceTimersByTimeAsync(50);
			await expect(hung).resolves.toBeUndefined();
		} finally {
			vi.useRealTimers();
		}
	});
});

describe('mergeHostFontFamilies', () => {
	it('lists the host families first, then the session ones, once each', () => {
		expect(mergeHostFontFamilies(['Brand', 'Hosted'], ['hosted', 'Mine'])).toStrictEqual([
			'Brand',
			'Hosted',
			'Mine',
		]);
		expect(mergeHostFontFamilies(undefined, null)).toStrictEqual([]);
	});
});
