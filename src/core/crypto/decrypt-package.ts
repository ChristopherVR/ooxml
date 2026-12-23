// Opening an encrypted package with its password (see `index.ts`), apart from writing one: a loader
// imports this only for a file that has a password.
import { parseOle2 } from '@christophervr/ole2/ole2-parser-read';
import {
	decryptAgilePackage,
	decryptStandardPackage,
	verifyAgileDataIntegrity,
	verifyAgilePassword,
	verifyStandardPassword,
	type DecryptOptions,
} from './decrypt';
import { openEncryptedPackage, toArrayBuffer, toBytes } from './detect';
import { parseEncryptionInfo } from './encryption-info';
import { IncorrectPasswordError } from './errors';
import type { EncryptionInfo, StandardEncryptionInfo } from './types';

export const isStandard = (
	info: EncryptionInfo | StandardEncryptionInfo,
): info is StandardEncryptionInfo => 'isStandard' in info && info.isStandard;

/** The two streams, or a descriptive error naming the missing one. */
export function streams(bytes: Uint8Array): { info: Uint8Array; data: Uint8Array } {
	const opened = openEncryptedPackage(bytes);
	if (opened) return { info: opened.encryptionInfo, data: opened.encryptedPackage };
	// Re-open to report which stream is missing (or let the compound-file parser explain).
	const file = parseOle2(toArrayBuffer(bytes));
	if (!file.getStream('EncryptionInfo')) {
		throw new Error(
			'EncryptionInfo stream not found. The file may not be an encrypted OOXML package.',
		);
	}
	throw new Error('EncryptedPackage stream not found. The file may be corrupted.');
}

/**
 * Decrypts a password-protected OOXML package (agile or Standard encryption) to the plain zip.
 *
 * @throws IncorrectPasswordError (`code: 'incorrect-password'`) when the password is wrong.
 * @throws DataIntegrityError (`code: 'data-integrity'`) when the agile HMAC does not match or
 *   is absent (pass `allowMissingIntegrity: true` to accept a package without one).
 *   Standard encryption has no integrity record at all: see `inspectOoxmlEncryption`.
 * @throws Error when the bytes are not an encrypted package or the scheme is unsupported.
 */
export async function decryptOoxmlPackage(
	input: Uint8Array | ArrayBuffer,
	password: string,
	options: DecryptOptions = {},
): Promise<Uint8Array> {
	const { info: infoStream, data } = streams(toBytes(input));
	const info = parseEncryptionInfo(infoStream);
	if (isStandard(info)) {
		const key = await verifyStandardPassword(info, password);
		if (!key) throw new IncorrectPasswordError();
		return new Uint8Array(await decryptStandardPackage(data, key));
	}
	const key = await verifyAgilePassword(info, password, options);
	if (!key) throw new IncorrectPasswordError();
	await verifyAgileDataIntegrity(info, key, data, options);
	return new Uint8Array(await decryptAgilePackage(data, key, info));
}
