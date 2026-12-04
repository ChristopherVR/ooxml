// @vitest-environment jsdom
// Word, Excel and Visio load the Google Fonts catalogue only once downloads are on: off, the lazy
// wrappers answer at once; on, they request what the shared loader would, unless the product was
// turned off (or pointed elsewhere) before the catalogue arrived.
import JSZip from 'jszip';
import { afterEach, describe, expect, it } from 'vitest';

import { prefetchWebfontsLazily, prepareWebfontsLazily } from './webfonts-lazy';
import { resetWebfontSessionCache } from './webfonts-browser';

const BASE = 'https://fonts.example.com/css2';
const notInstalled = () => false;
const settle = () => new Promise((resolve) => setTimeout(resolve, 30));
const link = (id = 'lazy-webfonts') => document.getElementById(id);

async function docxWith(font: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file('word/styles.xml', `<w:styles><w:rFonts w:ascii="${font}"/></w:styles>`);
	return zip.generateAsync({ type: 'uint8array' });
}

describe('lazy webfont loader', () => {
	afterEach(() => {
		for (const node of document.head.querySelectorAll('link')) node.remove();
		resetWebfontSessionCache();
	});

	it('answers at once when downloads are off, removing an early stylesheet', async () => {
		const early = document.createElement('link');
		early.id = 'lazy-webfonts-prefetch';
		document.head.append(early);
		const bytes = await docxWith('Calibri');
		prefetchWebfontsLazily({ document, linkId: 'lazy-webfonts', bytes, base: null }, () => null);
		expect(link('lazy-webfonts-prefetch')).toBeNull();
		const readiness = prepareWebfontsLazily(
			{ document, linkId: 'lazy-webfonts', runs: [{ family: 'Calibri', text: 'a' }], base: null },
			() => null,
		);
		expect(await readiness).toEqual({ href: null, families: [], unavailable: [], timedOut: false });
		expect(link()).toBeNull();
	});

	it('requests the clone once the catalogue has loaded, the early stylesheet first', async () => {
		const bytes = await docxWith('Calibri');
		const options = { document, linkId: 'lazy-webfonts', base: BASE };
		prefetchWebfontsLazily({ ...options, bytes, isLocallyInstalled: notInstalled }, () => BASE);
		const readiness = await prepareWebfontsLazily(
			{
				...options,
				runs: [{ family: 'Calibri', text: 'a' }],
				isLocallyInstalled: notInstalled,
				timeoutMs: 10,
			},
			() => BASE,
		);
		expect(readiness.href).toMatch(/^https:\/\/fonts\.example\.com\/css2\?family=Carlito/);
		expect(link()?.getAttribute('href')).toBe(readiness.href);
		// Settled by the load it served, so turning downloads off removes it.
		expect((link('lazy-webfonts-prefetch') as HTMLElement).dataset['pending']).toBeUndefined();
	});

	it('requests nothing when the product was turned off before the catalogue arrived', async () => {
		let base: string | null = BASE;
		const bytes = await docxWith('Calibri');
		const options = { document, linkId: 'lazy-webfonts', isLocallyInstalled: notInstalled };
		prefetchWebfontsLazily({ ...options, bytes, base: BASE }, () => base);
		const readiness = prepareWebfontsLazily(
			{ ...options, runs: [{ family: 'Calibri', text: 'a' }], base: BASE, timeoutMs: 10 },
			() => base,
		);
		base = null;
		expect((await readiness).href).toBeNull();
		await settle();
		expect(link()).toBeNull();
		expect(link('lazy-webfonts-prefetch')).toBeNull();
	});
});
