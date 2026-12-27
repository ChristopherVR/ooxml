import { describe, expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/missing-font-native.json';
import { drawingFontFamily, primaryFontFamily, visioFontStack } from './font-stack';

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
			'"Helvetica Neue", "Calibri", "Carlito", "Liberation Sans", "Arimo", "Arial", sans-serif',
		);
		expect(visioFontStack('Palatino')).toBe(
			'"Palatino", "Calibri", "Carlito", "Palatino Linotype", "Book Antiqua", serif',
		);
		expect(visioFontStack('Aptos Display')).toMatch(
			/^"Aptos Display", "Calibri", "Carlito", "Calibri Light"/u,
		);
		// A weight in the name still finds the family itself first.
		expect(visioFontStack('Bebas Neue Regular')).toMatch(
			/^"Bebas Neue Regular", "Bebas Neue", "Calibri", "Carlito", "Oswald"/u,
		);
		expect(drawingFontFamily(visioFontStack('Palatino'))).toBe('Palatino');
	});

	it('keeps the substitutes of a family that comes with Windows or Office', () => {
		for (const family of ['Arial', 'Georgia', 'Courier New', 'Franklin Gothic Medium', 'SimHei'])
			expect(visioFontStack(family), family).not.toContain('"Calibri"');
	});

	it('cannot be broken out of by a hostile family name', () => {
		expect(visioFontStack('Arial" onload="x')).toMatch(/^"Arial onload=x", /u);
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
