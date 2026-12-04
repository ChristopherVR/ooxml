import { expect, it } from 'vitest';
import { crc32, ieeeCrc32 } from './crc32';
it('retains standard CRC32 and incremental raw-state semantics', () => {
	const bytes = new TextEncoder().encode('123456789');
	expect((crc32(bytes) ^ 0xffffffff) >>> 0).toBe(0xcbf43926);
	expect(ieeeCrc32(bytes)).toBe(0xcbf43926);
	expect(crc32(bytes.subarray(4), crc32(bytes.subarray(0, 4)))).toBe(crc32(bytes));
});

it('gives the same register in script and native ranges, and across chunk boundaries', () => {
	const bytes = new Uint8Array(70_001);
	for (let i = 0; i < bytes.length; i++) bytes[i] = Math.imul(i, 2654435761) >>> 24;
	let slow = 0xffffffff;
	for (const byte of bytes) {
		slow ^= byte;
		for (let k = 0; k < 8; k++) slow = slow & 1 ? 0xedb88320 ^ (slow >>> 1) : slow >>> 1;
	}
	slow >>>= 0;
	expect(crc32(bytes)).toBe(slow);
	expect(ieeeCrc32(bytes)).toBe((slow ^ 0xffffffff) >>> 0);
	expect(ieeeCrc32(new Uint8Array(0))).toBe(0);
	for (const cut of [1, 3, 511, 512, 513, 40_000]) {
		expect(crc32(bytes.subarray(cut), crc32(bytes.subarray(0, cut)))).toBe(slow);
	}
});
