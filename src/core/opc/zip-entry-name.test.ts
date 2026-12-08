import { expect, it } from 'vitest';
import { decodeZipEntryName } from './zip-entry-name';

it('decodes the validated UTF-8 name window inside a larger package view', () => {
	const encoded = new TextEncoder().encode('\uFEFFword/A\u{1d11e}Z.xml');
	const bytes = new Uint8Array(encoded.length + 7).fill(0xaa);
	bytes.set(encoded, 4);
	const view = bytes.subarray(2, bytes.length - 1);
	expect(decodeZipEntryName(view, 2, 2 + encoded.length)).toBe('\uFEFFword/A\u{1d11e}Z.xml');
});
