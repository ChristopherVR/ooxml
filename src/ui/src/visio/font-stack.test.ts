import { afterEach, describe, expect, it, vi } from 'vitest';
import native from '../../../core/visio/__fixtures__/missing-font-native.json';
import { nameHostFonts } from '../fonts/font-set-events';
import {
	drawingFontFamily,
	fontStackLength,
	namedFontFamily,
	pdfFontFamily,
	primaryFontFamily,
	visioFontStack,
} from './font-stack';

describe('visioFontStack', () => {
	it('lists the metric-compatible clone after the drawing family', () => {
		const calibri = visioFontStack('Calibri');
		expect(calibri.startsWith('"Calibri", "Carlito"')).toBe(true);
		expect(calibri.endsWith('sans-serif')).toBe(true);
		expect(visioFontStack('Cambria')).toContain('"Caladea"');
		expect(visioFontStack('Georgia')).toContain('"Gelasio"');
	});

	it('draws a family nobody has in Calibri, as Visio does', () => {
		const calibri = visioFontStack('Calibri');
		expect(native).toEqual({ missing: 'Calibri', 'missing in Arial drawing': 'Calibri' });
		expect(visioFontStack('Private Face')).toBe(`"Private Face", ${calibri}`);
		expect(primaryFontFamily(visioFontStack('Private Face'))).toBe('Private Face');
	});

	it('draws a family that no Windows has in Calibri too, before its own substitutes', () => {
		expect(visioFontStack('Helvetica Neue')).toBe(
			'"Helvetica Neue", "Calibri", "Carlito", "Calibri (like)", "Liberation Sans", "Arimo", "Arial", sans-serif',
		);
		expect(visioFontStack('Palatino')).toBe(
			'"Palatino", "Calibri", "Carlito", "Calibri (like)", "Palatino Linotype", "Book Antiqua", serif',
		);
		for (const family of ['Aptos Serif', 'Aptos Mono'])
			expect(visioFontStack(family)).toMatch(/^"Aptos \w+", "Calibri", "Carlito"/u);
		expect(visioFontStack('Aptos Display')).toMatch(
			/^"Aptos Display", "Calibri", "Carlito", "Calibri \(like\)", "Calibri Light"/u,
		);
		// A weight in the name still finds the family itself first.
		expect(visioFontStack('Bebas Neue Regular')).toMatch(
			/^"Bebas Neue Regular", "Bebas Neue", "Calibri", "Carlito", "Calibri \(like\)", "Oswald"/u,
		);
		expect(drawingFontFamily(visioFontStack('Palatino'))).toBe('Palatino');
	});

	it('asks for the other font of the text before Calibri', () => {
		const calibri = visioFontStack('Calibri');
		const stack = visioFontStack('Private Face', 'Times New Roman');
		expect(stack).toMatch(/^"Private Face", "Times New Roman", .*"Tinos"/u);
		expect(stack.endsWith(calibri)).toBe(true);
		expect(visioFontStack('Private Face', 'Other Face')).toBe(
			`"Private Face", "Other Face", ${calibri}`,
		);
		expect(visioFontStack('Private Face', 'A" b;$&')).toBe(`"Private Face", "A b;$&", ${calibri}`);
		// Not for a font with a copy of its own, nor for Calibri itself.
		for (const family of ['Calibri', 'Cambria', 'Arial', 'Helvetica'])
			expect(visioFontStack(family, 'Times New Roman')).toBe(visioFontStack(family));
	});

	it('finds the fonts of such a list again for a PDF', () => {
		const stack = visioFontStack('Private Face', 'Times New Roman');
		expect(drawingFontFamily(stack)).toBe('Private Face');
		expect(namedFontFamily(stack)).toBe('Private Face');
		const inPdf = (...names: string[]) => pdfFontFamily(stack, new Set(names));
		expect(inPdf('Private Face', 'Times New Roman')).toBe('Private Face');
		expect(inPdf('Calibri', 'Times New Roman')).toBe('Times New Roman');
		expect(inPdf('Calibri')).toBe('Calibri');
	});

	it('finds them behind a face that stands before the name of its font too', () => {
		const stack = visioFontStack('Bahnschrift Condensed', 'MS PGothic');
		expect(stack).toMatch(/^"Bahnschrift Condensed \(face\)", .*"MS PGothic", /u);
		expect(drawingFontFamily(stack)).toBe('Bahnschrift Condensed');
		expect(pdfFontFamily(stack, new Set(['MS PGothic', 'Calibri']))).toBe('MS PGothic');
	});

	it('asks for Calibri before a name that a browser on Windows takes for another font', () => {
		expect(visioFontStack('Helvetica')).toBe(
			'"Calibri", "Carlito", "Calibri (like)", "Helvetica", "Liberation Sans", "Arimo", "Arial", sans-serif',
		);
		for (const family of ['Times', 'courier', 'MS Sans Serif', 'MS Serif']) {
			const stack = visioFontStack(family);
			expect(stack).toMatch(
				new RegExp(`^"Calibri", "Carlito", "Calibri \\(like\\)", "${family}"`, 'u'),
			);
			expect(drawingFontFamily(stack)).toBe(family);
			expect(namedFontFamily(stack)).toBe(family);
		}
		// One that the host supplies is there.
		const owner = {};
		nameHostFonts(owner, [{ family: 'Helvetica' }]);
		expect(visioFontStack('Helvetica')).toMatch(/^"Helvetica", /u);
		nameHostFonts(owner, null);
		expect(visioFontStack('Helvetica')).toMatch(/^"Calibri", /u);
	});

	it('writes a missing font in a PDF as Calibri, unless a font is supplied for it', () => {
		const pdf = (family: string, ...supplied: string[]) =>
			pdfFontFamily(visioFontStack(family), { has: (name) => supplied.includes(name) });
		for (const family of ['Times', 'Courier', 'Palatino', 'Private Mono']) {
			expect(pdf(family)).toBe('Calibri');
			expect(pdf(family, 'Carlito')).toBe('Carlito');
			expect(pdf(family, 'Carlito', family)).toBe(family);
		}
		expect(pdf('Times New Roman')).toBe('Times New Roman');
		expect(pdfFontFamily('Segoe UI, sans-serif', { has: () => false })).toBe(
			'Segoe UI, sans-serif',
		);
	});

	it('keeps the substitutes of a family that comes with Windows or Office', () => {
		for (const family of ['Arial', 'Georgia', 'Courier New', 'Franklin Gothic Medium', 'SimHei'])
			expect(visioFontStack(family), family).not.toContain('"Calibri"');
	});

	it('cannot be broken out of by a hostile family name', () => {
		expect(visioFontStack('Arial" onload="x')).toMatch(/^"Arial onload=x", /u);
	});
});

describe('visioFontStack with the fonts of the reader', () => {
	/** A page whose canvas measures the `there` fonts otherwise than the generic ones. */
	async function page(there: Set<string>) {
		const fonts = new EventTarget();
		Object.defineProperty(document, 'fonts', { configurable: true, value: fonts });
		const measured = vi
			.spyOn(HTMLCanvasElement.prototype, 'getContext')
			.mockImplementation(function () {
				return {
					font: '',
					measureText(this: { font: string }) {
						const first = /"([^"]+)"/u.exec(this.font)?.[1];
						return { width: first !== undefined && there.has(first) ? 2 : 1 };
					},
				} as never;
			} as never);
		vi.resetModules();
		return { fonts, measured, stacks: await import('./font-stack') };
	}
	afterEach(() => {
		vi.restoreAllMocks();
		vi.resetModules();
		delete (document as { fonts?: unknown }).fonts;
	});

	it('leaves letters that an installed font lacks to Calibri, as Visio does', async () => {
		const { stacks, measured } = await page(new Set(['Gill Sans MT', 'Rockwell Nova Cond (face)']));
		for (const family of ['Gill Sans MT', 'Rockwell Nova Cond']) {
			const stack = stacks.visioFontStack(family, 'MS PGothic');
			expect(stack).toBe(stacks.visioFontStack(family));
			expect(stack).not.toContain('MS PGothic');
			expect(stacks.drawingFontFamily(stack)).toBe(family);
		}
		const calls = measured.mock.calls.length;
		stacks.visioFontStack('Gill Sans MT', 'MS PGothic');
		// Nor does it ask for a font that has no such list.
		stacks.visioFontStack('Arial', 'MS PGothic');
		expect(measured).toHaveBeenCalledTimes(calls);
		expect(stacks.visioFontStack('Missing', 'MS PGothic')).toMatch(/^"Missing", "MS PGothic", /u);
	});

	it.each(['loadingdone', 'ooxml-fontschange'])(
		'drops the other font once the first one is there, before an editor hears %s',
		async (event) => {
			const there = new Set<string>();
			const { fonts, stacks } = await page(there);
			const painted = stacks.visioFontStack('Host Face', 'MS PGothic');
			expect(painted).toContain('"MS PGothic"');
			const again: string[] = [];
			fonts.addEventListener(event, () =>
				again.push(stacks.visioFontStack('Host Face', 'MS PGothic')),
			);
			there.add('Host Face');
			fonts.dispatchEvent(new Event(event));
			expect(again).toEqual([stacks.visioFontStack('Host Face')]);
			// A list painted before that is still read back.
			expect(stacks.drawingFontFamily(painted)).toBe('Host Face');
			expect(stacks.namedFontFamily(painted)).toBe('Host Face');
			expect(stacks.pdfFontFamily(painted, new Set(['MS PGothic']))).toBe('MS PGothic');
			expect(stacks.pdfFontFamily(again[0]!, new Set(['Host Face']))).toBe('Host Face');
			there.clear();
			fonts.dispatchEvent(new Event(event));
			expect(stacks.visioFontStack('Host Face', 'MS PGothic')).toBe(painted);
			expect(stacks.drawingFontFamily(again[0]!)).toBe('Host Face');
		},
	);
});

describe('fontStackLength', () => {
	it('counts what a list takes in a file, which the added names do not push past the plain list', () => {
		const second = [
			undefined,
			'MS PGothic',
			'\uff2d\uff33 \uff30\u30b4\u30b7\u30c3\u30af',
			'Arial',
		];
		for (const family of [
			'Calibri',
			'Arial Narrow',
			'Segoe UI Light',
			'Franklin Gothic Demi Cond',
			'Bahnschrift SemiBold SemiConden',
			'Bodoni MT Poster Compressed',
			'\uff2d\uff33 \u30b4\u30b7\u30c3\u30af',
			'A&B',
			'X',
		])
			for (const fallback of second) {
				const stack = visioFontStack(family, fallback);
				const text = document.createElementNS('http://www.w3.org/2000/svg', 'text');
				text.setAttribute('font-family', stack);
				const written = new TextEncoder().encode(
					new XMLSerializer().serializeToString(text),
				).length;
				const empty = '<text xmlns="http://www.w3.org/2000/svg" font-family=""/>'.length;
				const length = fontStackLength(family, fallback);
				expect(length * 6, stack).toBeGreaterThanOrEqual(written - empty - 6);
				const plain = visioFontStack(family).replace(/"[^"]+ \((?:face|like)\)", /gu, '');
				expect(length, stack).toBeLessThanOrEqual(plain.length);
			}
	});
});

describe('primaryFontFamily', () => {
	it('reads back the drawing family from a painted list', () => {
		expect(primaryFontFamily(visioFontStack('Times New Roman'))).toBe('Times New Roman');
		expect(primaryFontFamily(visioFontStack('A, B'))).toBe('A, B');
		expect(primaryFontFamily('Segoe UI, sans-serif')).toBe('Segoe UI');
		expect(primaryFontFamily('')).toBe('');
	});
});
