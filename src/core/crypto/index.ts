// OOXML package encryption ([MS-OFFCRYPTO]), shared by every format: a password-to-open .xlsx,
// .docx or .pptx is a compound file (CFB, from ole2, inlined at build time) holding an
// `EncryptionInfo` stream and the AES-encrypted zip in `EncryptedPackage`. Agile (Office 2010+)
// and Standard (Office 2007) are decrypted; agile is written by default.
//
// Moved from the pptx area (`src/core/pptx/core/utils/ooxml-crypto*.ts`, `encryption-detection.ts`;
// see PROVENANCE.md). Not re-exported from the root entry: it pulls the CFB codec in.
export { createOfficeGuid } from './uuid';
import { verifyAgilePassword, verifyStandardPassword, type DecryptOptions } from './decrypt';
import { isStandard, streams } from './decrypt-package';
import { openEncryptedPackage, toBytes } from './detect';
import { parseEncryptionInfo } from './encryption-info';

export { decryptOoxmlPackage } from './decrypt-package';
export { encryptOoxmlPackage } from './encrypt-package';
export {
	DataIntegrityError,
	IncorrectPasswordError,
	PasswordRequiredError,
	isOoxmlCryptoError,
	type OoxmlCryptoErrorCode,
} from './errors';
export {
	EncryptedFileError,
	detectFileFormat,
	isCompoundFile,
	isEncryptedOoxmlPackage,
	openEncryptedPackage,
	type EncryptedPackageStreams,
	type FileFormatDetection,
} from './detect';
export type {
	EncryptionAlgorithm,
	EncryptionInfo,
	EncryptionOptions,
	EncryptionScheme,
	StandardEncryptionInfo,
} from './types';
export { RC4_ALG_ID, parseEncryptionInfo } from './encryption-info';
export {
	BLOCK_KEYS,
	computeStandardKeyBase,
	deriveAgileKey,
	deriveStandardKey,
	deriveStandardKeyFromBase,
	generateIV,
} from './key-derivation';
export {
	decryptAgilePackage,
	decryptStandardPackage,
	verifyAgileDataIntegrity,
	verifyAgilePassword,
	verifyStandardPassword,
	type DecryptOptions,
} from './decrypt';
export { encryptAgilePackage, encryptStandardPackage } from './encrypt';
export {
	buildAgileEncryptionInfoXml,
	buildEncryptionInfoStream,
	buildStandardEncryptionInfoStream,
} from './encryption-info-write';

/** What an encrypted package offers, from {@link inspectOoxmlEncryption}. */
export interface OoxmlEncryptionSummary {
	scheme: 'agile' | 'standard';
	/**
	 * Whether the ciphertext is authenticated. False for Standard encryption (no HMAC exists in
	 * the scheme, so a decrypted package may have been modified) and for an agile package whose
	 * `dataIntegrity` was stripped.
	 */
	integrityProtected: boolean;
}

/** The scheme of an encrypted package and whether it is integrity protected; no password needed. */
export function inspectOoxmlEncryption(input: Uint8Array | ArrayBuffer): OoxmlEncryptionSummary {
	const info = parseEncryptionInfo(streams(toBytes(input)).info);
	if (isStandard(info)) return { scheme: 'standard', integrityProtected: false };
	return { scheme: 'agile', integrityProtected: info.dataIntegrity !== undefined };
}

/** Whether `password` opens the encrypted package, without decrypting it. Never throws. */
export async function verifyOoxmlPackagePassword(
	input: Uint8Array | ArrayBuffer,
	password: string,
	options: DecryptOptions = {},
): Promise<boolean> {
	try {
		const opened = openEncryptedPackage(input);
		if (!opened) return false;
		const info = parseEncryptionInfo(opened.encryptionInfo);
		const key = isStandard(info)
			? await verifyStandardPassword(info, password)
			: await verifyAgilePassword(info, password, options);
		return key !== null;
	} catch {
		return false;
	}
}
