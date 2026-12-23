import { readFileSync } from 'node:fs';
import { describe, expect, it, vi } from 'vitest';
import { isOoxmlCryptoError } from '../../crypto/errors';
import { detectDocumentFormat, loadDocument } from './detect';

// The decryption downloads for a protected document only; here that download fails, as offline.
vi.mock('../../crypto/decrypt-package', () => {
	throw new TypeError('Failed to fetch dynamically imported module');
});

const encrypted = () =>
	new Uint8Array(readFileSync(new URL('./__fixtures__/word-encrypted.docx', import.meta.url)));

describe('a protected document whose decryption cannot be downloaded', () => {
	it('is still recognised and still asks for its password', async () => {
		expect(detectDocumentFormat(encrypted())).toBe('encrypted');
		await expect(loadDocument(encrypted())).rejects.toMatchObject({ code: 'password-required' });
	});

	it('rejects with an error that is not a wrong password', async () => {
		// The editor asks again after a wrong password and reports every other error.
		const error = await loadDocument(encrypted(), { password: 'any' }).then(
			() => undefined,
			(reason: unknown) => reason,
		);
		expect(error).toBeInstanceOf(Error);
		expect(isOoxmlCryptoError(error)).toBe(false);
	});
});
