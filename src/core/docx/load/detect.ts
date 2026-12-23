import { isEncryptedOoxmlPackage } from '../../crypto/detect';
import { PasswordRequiredError } from '../../crypto/errors';
import type { LoadedDocument } from '../model';
import type { DocxLoadLimits } from '../package-limits';
import { prepareListNumberFormats } from '../numbering-list-format';
import { loadDocx } from '../parse';
import { sniffFlatOdfText, sniffOdfText } from './odf-mimetype';
import { rtfStart } from './rtf-header';

/**
 * A detected document format. `'encrypted'` is a .docx saved with a password to open (a compound
 * file holding EncryptionInfo and EncryptedPackage), not a Word 97-2003 .doc.
 */
export type DocumentFormat = 'docx' | 'doc' | 'encrypted' | 'rtf' | 'odt' | 'fodt';

const isZip = (bytes: Uint8Array): boolean =>
	bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;

export function detectDocumentFormat(input: Uint8Array | ArrayBuffer): DocumentFormat {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	if (
		[0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1].every((value, index) => bytes[index] === value)
	)
		return isEncryptedOoxmlPackage(bytes) ? 'encrypted' : 'doc';
	if (isZip(bytes)) return sniffOdfText(bytes) ? 'odt' : 'docx';
	if (rtfStart(bytes) !== undefined) return 'rtf';
	if (sniffFlatOdfText(bytes)) return 'fodt';
	throw new Error(
		'Unsupported file. Open a DOCX, Word 97-2003 DOC, RTF, ODT, OTT or FODT document.',
	);
}

export interface LoadDocumentOptions {
	/**
	 * The password to open an encrypted (password-protected) .docx. Without it such a file throws
	 * `PasswordRequiredError` (`code: 'password-required'`); a wrong one throws
	 * `IncorrectPasswordError` (`code: 'incorrect-password'`).
	 */
	password?: string;
	/** Size limits on the package and its parts (see {@link DocxLoadLimits}). */
	limits?: DocxLoadLimits;
}

export const ENCRYPTED_WARNING =
	'This document was opened with a password. Saving writes it without the password; encrypt the saved bytes again to keep it protected.';

/** Sniff content, never trust a user-supplied filename extension. */
export async function loadDocument(
	input: Uint8Array | ArrayBuffer,
	options: LoadDocumentOptions = {},
): Promise<LoadedDocument> {
	const format = detectDocumentFormat(input);
	if (format === 'doc') return (await import('./legacy-doc')).loadLegacyDoc(input, options.limits);
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	if (format === 'rtf' || format === 'odt' || format === 'fodt') {
		const loaded =
			format === 'rtf'
				? await (await import('./rtf')).loadRtf(bytes, options.limits)
				: format === 'odt'
					? await (await import('./odt')).loadOdt(bytes, options.limits)
					: await (await import('./odt')).loadFlatOdt(bytes, options.limits);
		// Their list formats are drawn by the same formatters `loadDocx` prepares.
		await prepareListNumberFormats(loaded.model.numberingCatalog);
		return { ...loaded, requiresConversionCopy: true };
	}
	const docxOptions = options.limits ? { limits: options.limits } : {};
	if (format === 'docx') return loadDocx(input, docxOptions);
	if (options.password === undefined) {
		throw new PasswordRequiredError(
			'This document is password protected. Enter the password to open it.',
		);
	}
	// Few documents have a password, so the code that opens one downloads only for them.
	const { decryptOoxmlPackage } = await import('../../crypto/decrypt-package');
	const plain = await decryptOoxmlPackage(input, options.password);
	if (!isZip(plain)) throw new Error('The decrypted file is not a Word document package.');
	const loaded = await loadDocx(plain, docxOptions);
	loaded.model.warnings.push(ENCRYPTED_WARNING);
	return {
		...loaded,
		encryptedSource: true,
		requiresConversionCopy: true,
		...(loaded.vba?.hasProject ? { convertedVbaPackage: () => plain.slice() } : {}),
	};
}
