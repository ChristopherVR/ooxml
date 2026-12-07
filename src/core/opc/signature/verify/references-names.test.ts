import { describe, expect, it } from 'vitest';
import { computeDigestBase64 } from './references';

// A DigestMethod/@Algorithm read from a signature part is looked up in a plain table, so a name of
// an Object.prototype member must be an unsupported algorithm, not a function handed to the hash.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

describe('reference digest algorithm names', () => {
	it.each(NAMES)('treats %s as an unsupported algorithm', (name) => {
		expect(computeDigestBase64(new Uint8Array([1, 2, 3]), name)).toBeUndefined();
	});
	it('still digests a real algorithm', () => {
		expect(computeDigestBase64(new Uint8Array([]), 'http://www.w3.org/2001/04/xmlenc#sha256')).toBe(
			'47DEQpj8HBSa+/TImW+5JCeuQeRkm5NMpJWZG3hSuFU=',
		);
	});
});
