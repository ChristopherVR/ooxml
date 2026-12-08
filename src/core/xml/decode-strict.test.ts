import { describe, expect, it } from 'vitest';

import { decodeXmlBytesStrict } from './decode-strict';
import { decodeXmlBytes } from './decode';

describe('strict XML byte decoding', () => {
	it('strips the byte order mark, retaining supplementary XML characters', () => {
		const text = '<w:t>A𝄞Z</w:t>';
		const units = Array.from({ length: text.length }, (_, i) => text.charCodeAt(i));
		const le = Uint8Array.from([0xff, 0xfe, ...units.flatMap((u) => [u & 255, u >>> 8])]);
		const be = Uint8Array.from([0xfe, 0xff, ...units.flatMap((u) => [u >>> 8, u & 255])]);
		const utf8 = new TextEncoder().encode(`\ufeff${text}`);
		for (const bytes of [utf8, le, be, le.subarray(2), be.subarray(2)]) {
			expect(decodeXmlBytesStrict(bytes)).toBe(text);
			expect(decodeXmlBytes(bytes)).toBe(text);
		}
	});

	it('rejects malformed text and leaves replacement mode available', () => {
		const malformed = [
			[0xef, 0xbb, 0xbf, 0xc0, 0x80],
			[0xff, 0xfe, 0x34, 0xd8, 0x41],
			[0xfe, 0xff, 0xd8, 0x34, 0, 0x41],
		];
		for (const octets of malformed) {
			const bytes = Uint8Array.from(octets);
			expect(() => decodeXmlBytesStrict(bytes)).toThrow(TypeError);
			expect(() => decodeXmlBytes(bytes)).toThrow(TypeError);
			expect(decodeXmlBytes(bytes, { fatal: false })).toContain('\ufffd');
			const bomLength = octets[0] === 0xef ? 3 : 2;
			expect(decodeXmlBytesStrict(bytes.subarray(0, bomLength))).toBe('');
		}
	});
});
