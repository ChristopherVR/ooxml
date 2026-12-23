import { describe, expect, it } from 'vitest';
import { cffKeying } from './cff';
import { parseTrueType } from './parse';
import { cffTable, KEYED, NAMED, syntheticOpenType } from './test-support/synthetic-opentype';

describe('CFF outlines', () => {
	it('tells glyph-named from CID-keyed fonts', () => {
		expect(cffKeying(cffTable(NAMED))).toBe('name');
		expect(cffKeying(cffTable(KEYED))).toBe('cid');
	});
	it('refuses every truncation of a table without reading past it', () => {
		const table = cffTable(NAMED);
		for (let length = 0; length < table.length; length++)
			expect(cffKeying(table.slice(0, length))).toBeUndefined();
	});
	it('are parsed only when asked for, and are then measured but not drawn', () => {
		const font = syntheticOpenType();
		expect(parseTrueType(font)).toBeUndefined();
		const parsed = parseTrueType(font, { cff: cffKeying })!;
		expect(parsed.glyphFor(0x41)).toBeGreaterThan(0);
		expect(parsed.outline(1)).toHaveLength(0);
		expect(parseTrueType(syntheticOpenType(KEYED), { cff: cffKeying })?.glyphCount).toBe(4);
		expect(parseTrueType(font, { cff: () => undefined })).toBeUndefined();
	});
});
