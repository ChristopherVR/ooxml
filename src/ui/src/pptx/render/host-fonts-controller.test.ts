import { afterEach, describe, expect, it, vi } from 'vitest';

import { FONT_SET_CHANGE_EVENT } from '../../fonts/host-fonts';
import { collectFontFaceCss } from './foreign-object-font-embed';
import { collectHostFontFaceCss } from './host-font-face-css';
import {
	createPptxHostFonts,
	mergeHostFontFamilies,
	waitForHostFonts,
} from './host-fonts-controller';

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
