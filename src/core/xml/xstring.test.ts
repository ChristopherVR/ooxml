import { describe, expect, it } from 'vitest';
import { buildXml, parseXml } from './xml';
import { hasNonXml, stripNonXml } from './xml-chars';
import { decodeXstring, encodeXstring } from './xstring';

describe('xstring', () => {
	it('finds and strips what XML 1.0 cannot carry, keeping tab, line breaks and pairs', () => {
		expect(hasNonXml('a\tb\nc\rd\u{1f600}')).toBe(false);
		for (const bad of [
			'\u0000',
			'\u0001',
			'\u000b',
			'\u001f',
			'\ufffe',
			'\uffff',
			'\ud800',
			'\udc00',
		])
			expect(hasNonXml(`a${bad}b`), JSON.stringify(bad)).toBe(true);
		expect(stripNonXml('a\u0001\ud800b\u{1f600}\udc00\uffffc')).toBe('ab\u{1f600}c');
	});

	it('encodes as Excel saves (_xHHHH_, _x005F_ for a literal escape) and decodes back', () => {
		expect(encodeXstring('a\u0001b _x0041_ c')).toBe('a_x0001_b _x005F_x0041_ c');
		expect(encodeXstring('_xlfn.SUM _x12_ plain')).toBe('_xlfn.SUM _x12_ plain');
		expect(encodeXstring('a\rb')).toBe('a\rb');
		expect(encodeXstring('a\rb', { carriageReturn: true })).toBe('a_x000D_b');
		expect(encodeXstring('\ud800x\udc00')).toBe('_xD800_x_xDC00_');
		for (const text of ['a\u0001b _x0041_', '_x005F_', '\ud800\u0000\uffff\r', 'x_x0000_y'])
			expect(decodeXstring(encodeXstring(text, { carriageReturn: true }))).toBe(text);
		// Excel writes the hex in either case.
		expect(decodeXstring('ti_x0001_tle _x005f_x0041_')).toBe('ti\u0001tle _x0041_');
	});

	it('the DOM serializer drops characters XML cannot carry so the part stays well-formed', () => {
		const doc = parseXml('<a b="1">x</a>');
		doc.documentElement.textContent = 'a\u0001b\ud800c\uffffd';
		doc.documentElement.setAttribute('b', 'q\u0002\udc00r');
		const xml = buildXml(doc);
		expect(xml).toBe('<a b="qr">abcd</a>');
		expect(() => parseXml(xml)).not.toThrow();
	});
});
