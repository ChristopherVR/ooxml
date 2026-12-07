import { describe, expect, it } from 'vitest';
import { computeDigestBase64 } from './digest';

// Ds:DigestMethod/@Algorithm is looked up in a plain table.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

describe('digest algorithms that name Object.prototype members', () => {
	it.each(PROTOTYPE_NAMES)('%s is an unsupported algorithm', async (alg) => {
		await expect(computeDigestBase64(new Uint8Array([1, 2, 3]), alg)).resolves.toBeUndefined();
	});
	it('still digests a real algorithm', async () => {
		await expect(
			computeDigestBase64(new Uint8Array([1, 2, 3]), 'http://www.w3.org/2001/04/xmlenc#sha256'),
		).resolves.toMatch(/^[A-Za-z0-9+/]+=*$/);
	});
});
