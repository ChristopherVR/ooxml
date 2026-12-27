import { describe, expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/missing-font-native.json';
import { primaryFontFamily, visioFontStack } from './font-stack';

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
