// Writing an encrypted package (see `index.ts`), apart from opening one.
import { toBytes } from './detect';
import { encryptAgile, encryptStandard } from './encrypt';
import type { EncryptionOptions } from './types';

/**
 * Encrypts an OOXML package (the zip bytes of a .xlsx, .docx, .pptx, ...) with a password to
 * open. Writes the agile scheme (AES-256, SHA-512, 100,000 spins: what Office 2010+ writes) by
 * default; `encryptionScheme: 'standard'` writes the Office 2007 scheme.
 */
export function encryptOoxmlPackage(
	input: Uint8Array | ArrayBuffer,
	password: string,
	options: EncryptionOptions = {},
): Promise<Uint8Array> {
	const bytes = toBytes(input);
	return options.encryptionScheme === 'standard'
		? encryptStandard(bytes, password, options)
		: encryptAgile(bytes, password, options);
}
