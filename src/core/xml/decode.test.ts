import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { guardZip } from '../opc/zip-limits';
import { decodeXmlPartText } from './decode';

const text = '<?xml version="1.0" encoding="UTF-16"?><a t="café 中文 😀"/>';
const decoded = '<?xml version="1.0" encoding="UTF-8"?><a t="café 中文 😀"/>';

function utf16(value: string, order: 'le' | 'be', bom: boolean): Uint8Array {
	const out = new Uint8Array((value.length + (bom ? 1 : 0)) * 2);
	const view = new DataView(out.buffer);
	let at = 0;
	const put = (unit: number) => {
		view.setUint16(at, unit, order === 'le');
		at += 2;
	};
	if (bom) put(0xfeff);
	for (let i = 0; i < value.length; i++) put(value.charCodeAt(i));
	return out;
}

describe('decodeXmlPartText', () => {
	it.each([
		['UTF-16 LE with a BOM', utf16(text, 'le', true)],
		['UTF-16 BE with a BOM', utf16(text, 'be', true)],
		['UTF-16 LE without a BOM', utf16(text, 'le', false)],
		['UTF-16 BE without a BOM', utf16(text, 'be', false)],
	])('decodes %s and names UTF-8 in the declaration', (_name, bytes) => {
		expect(decodeXmlPartText(bytes)).toBe(decoded);
	});

	it('rewrites a single-quoted and a lower-case declaration, and only the declaration', () => {
		const value = `<?xml version='1.0' encoding='utf-16le'?><a t="encoding=&quot;UTF-16&quot;"/>`;
		expect(decodeXmlPartText(utf16(value, 'le', true))).toBe(
			`<?xml version='1.0' encoding='UTF-8'?><a t="encoding=&quot;UTF-16&quot;"/>`,
		);
	});

	it('keeps the body after the declaration and leaves a long malformed prolog alone', () => {
		const body = `${decoded}${'<b/>'.repeat(2000)}`;
		expect(decodeXmlPartText(utf16(`${text}${'<b/>'.repeat(2000)}`, 'le', true))).toBe(body);
		const malformed = `<?xml ${'x'.repeat(3_000_000)}`;
		expect(decodeXmlPartText(utf16(malformed, 'le', true))).toBe(malformed);
	});

	it('leaves a UTF-8 part as it was, a UTF-8 byte order mark included', () => {
		const body = new TextEncoder().encode('<a t="café"/>');
		expect(decodeXmlPartText(body)).toBe('<a t="café"/>');
		expect(decodeXmlPartText(Uint8Array.of(0xef, 0xbb, 0xbf, ...body))).toBe('﻿<a t="café"/>');
		const declared = new TextEncoder().encode('<?xml version="1.0" encoding="UTF-16"?><a/>');
		expect(decodeXmlPartText(declared)).toBe('<?xml version="1.0" encoding="UTF-16"?><a/>');
	});
});

describe('guardZip text reads', () => {
	it('decodes a UTF-16 XML or relationship part, and reads other parts as UTF-8', async () => {
		const zip = new JSZip()
			.file('a.xml', utf16(text, 'le', true))
			.file('_rels/.rels', utf16(text, 'be', true))
			.file('a.txt', utf16(text, 'le', true));
		const guarded = guardZip(
			await JSZip.loadAsync(await zip.generateAsync({ type: 'uint8array' })),
		);
		expect(await guarded.file('a.xml')!.async('string')).toBe(decoded);
		expect(await guarded.file('_rels/.rels')!.async('string')).toBe(decoded);
		expect(await guarded.file('a.txt')!.async('string')).not.toBe(decoded);
		expect(await guarded.file('a.xml')!.async('uint8array')).toEqual(utf16(text, 'le', true));
	});
});
