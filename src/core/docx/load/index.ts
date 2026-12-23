// Document format detection and loading: DOCX (OPC zip), password-protected (encrypted) .docx
// through the shared crypto area, Word 97-2003 .doc (OLE2 compound file), RTF, ODT/OTT and FODT. The legacy reader
// and the encrypted-package container inline the shared `@christophervr/ole2` codecs at build
// time (see tsup.config.ts).
export {
	detectDocumentFormat,
	ENCRYPTED_WARNING,
	loadDocument,
	type DocumentFormat,
	type LoadDocumentOptions,
} from './detect';
export { LegacyDocError, loadLegacyDoc } from './legacy-doc';
export async function rtfClipboardContent(rtf: string) {
	return (await import('./rtf-clipboard')).rtfClipboardContent(rtf);
}
export {
	DataIntegrityError,
	IncorrectPasswordError,
	PasswordRequiredError,
	isOoxmlCryptoError,
	type OoxmlCryptoErrorCode,
} from '../../crypto/errors';
export { isEncryptedOoxmlPackage } from '../../crypto/detect';
export { encryptOoxmlPackage } from '../../crypto/encrypt-package';
export type { EncryptionOptions } from '../../crypto/types';
