import { Buffer } from 'node:buffer';
import { describe, expect, it } from 'vitest';
import { encodeBase64 } from './base64';

describe('standard padded base64 output', () => {
	it.each([0, 1, 2, 3, 254, 255, 256, 1027])('encodes just a %i-byte view', (length) => {
		const storage = Uint8Array.from({ length: length + 9 }, (_, index) => (index * 31) & 255);
		const bytes = storage.subarray(3, 3 + length);
		expect(encodeBase64(bytes)).toBe(Buffer.from(bytes).toString('base64'));
	});

	it('preserves standard padding when native base64 is unavailable', () => {
		const prototype = Uint8Array.prototype;
		const previous = Object.getOwnPropertyDescriptor(prototype, 'toBase64');
		if (previous)
			Object.defineProperty(prototype, 'toBase64', { configurable: true, value: undefined });
		try {
			expect(encodeBase64(Uint8Array.of(255))).toBe('/w==');
			expect(encodeBase64(Uint8Array.of(255, 255))).toBe('//8=');
			expect(encodeBase64(Uint8Array.of(255, 255, 255))).toBe('////');
		} finally {
			if (previous) Object.defineProperty(prototype, 'toBase64', previous);
		}
	});
});
