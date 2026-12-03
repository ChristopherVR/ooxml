import { describe, expect, it } from 'vitest';
import { EmailBudget, EmailLimitError } from './limits';
import { decompressRtf, rtfCompressedCrc } from './rtf-compressed';
import { compressRtfLiterals } from './test-support/msg-builder';

const hex = (text: string) => Uint8Array.from(text.split(/\s+/).map((byte) => parseInt(byte, 16)));
const ascii = (bytes: Uint8Array) => new TextDecoder('latin1').decode(bytes);

describe('compressed RTF ([MS-OXRTFCP])', () => {
	it('decompresses the specification example with dictionary references', () => {
		// [MS-OXRTFCP] 3.1.1, "Example 1: Simple Compressed RTF".
		const input = hex(
			'2d 00 00 00 2b 00 00 00 4c 5a 46 75 f1 c5 c7 a7 03 00 0a 00 72 63 70 67 31 32 35 42 32 0a f3 20 68 65 6c 09 00 20 62 77 05 b0 6c 64 7d 0a 80 0f a0',
		);
		const result = decompressRtf(input, new EmailBudget());
		expect(ascii(result.bytes)).toBe('{\\rtf1\\ansi\\ansicpg1252\\pard hello world}\r\n');
		expect(result.warning).toBeUndefined();
	});

	it('reports a CRC mismatch but still returns the bytes', () => {
		const input = compressRtfLiterals('{\\rtf1 hi}');
		input[12]! ^= 0xff;
		const result = decompressRtf(input, new EmailBudget());
		expect(ascii(result.bytes)).toBe('{\\rtf1 hi}');
		expect(result.warning).toMatch(/CRC/);
	});

	it('reads the uncompressed form', () => {
		const body = new TextEncoder().encode('{\\rtf1 plain}');
		const input = new Uint8Array(16 + body.length);
		const view = new DataView(input.buffer);
		view.setUint32(0, body.length + 12, true);
		view.setUint32(4, body.length, true);
		view.setUint32(8, 0x414c454d, true);
		input.set(body, 16);
		expect(ascii(decompressRtf(input, new EmailBudget()).bytes)).toBe('{\\rtf1 plain}');
	});

	it('refuses a declared size past the limit before allocating it', () => {
		const input = compressRtfLiterals('{\\rtf1 x}');
		new DataView(input.buffer).setUint32(4, 0xffffffff, true);
		expect(() => decompressRtf(input, new EmailBudget())).toThrow(EmailLimitError);
	});

	it('computes the CRC without inversion', () => {
		expect(rtfCompressedCrc(new Uint8Array())).toBe(0);
	});
});
