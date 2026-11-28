// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { createWorkbook } from 'ooxml-core/xlsx';
import { buildPrintHtml } from './print-pages';
import { printFontCss, printFontsLoaded, withPrintFonts } from './print-fonts';

const ttf = new Uint8Array([0, 1, 0, 0, 9]);
const woff2 = new Uint8Array([0x77, 0x4f, 0x46, 0x32, 1]);

describe('print fonts', () => {
	it('writes each host font file as a data: @font-face rule with its style', () => {
		const css = printFontCss([
			{ family: 'Acme', data: ttf },
			{ family: 'Acme', data: woff2, bold: true, italic: true },
		]);
		expect(css).toContain('font-family: "Acme";');
		expect(css).toContain('src: url("data:font/ttf;base64,AAEAAAk=") format("truetype");');
		expect(css).toContain('data:font/woff2;base64,');
		expect(css).toMatch(/font-weight: 700;\s+font-style: italic;/);
	});

	it('leaves out a family that would end the rule or the style element, and empty files', () => {
		const css = printFontCss([
			{ family: 'Evil"}</style><script>', data: ttf },
			{ family: 'Empty', data: new Uint8Array() },
		]);
		expect(css).toBe('');
		expect(css).not.toContain('Empty');
	});

	it('adds the rules to the head of the print document, and nothing without fonts', () => {
		const html = buildPrintHtml(createWorkbook(), 0, 'Book1.xlsx');
		expect(withPrintFonts(html, [])).toBe(html);
		const printed = withPrintFonts(html, [{ family: 'Acme', data: ttf }]);
		const doc = new DOMParser().parseFromString(printed, 'text/html');
		expect(doc.head.querySelector('style[data-xve-host-fonts]')?.textContent).toContain('"Acme"');
	});

	it('does not wait in a document without host fonts or a FontFaceSet', async () => {
		await expect(printFontsLoaded(document)).resolves.toBeUndefined();
	});
	it("adds the host's FontFace entries to the print document's own set and waits for them", async () => {
		const faces = new Set<unknown>();
		const set = Object.assign(new EventTarget(), {
			add: (face: unknown) => faces.add(face),
			delete: (face: unknown) => faces.delete(face),
			has: (face: unknown) => faces.has(face),
			[Symbol.iterator]: () => faces.values(),
		});
		let loaded = false;
		const face = {
			family: 'Host Face',
			status: 'unloaded',
			load: () => Promise.resolve().then(() => (loaded = true)),
		} as unknown as FontFace;
		const doc = { fonts: set, querySelector: () => null } as unknown as Document;
		await printFontsLoaded(doc, [face, { family: 'Acme', data: ttf }]);
		// The byte entry goes in as a data: rule (above); only the FontFace is added to the set.
		expect([...faces]).toEqual([face]);
		expect(loaded).toBe(true);
	});
});
