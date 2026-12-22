// The password digest of a protected sheet (`table:protection-key`, ODF 1.3 Part 3, 19.701 and
// 19.702). The digest covers the password alone, so it cannot be made from Excel's salted hash or
// 16-bit verifier, nor the other way round.
import { decodeBase64 } from '../../digest/base64';
import type { OdfProtectionKey } from '../model';
import { esc } from './odf';

/** The IRIs of ODF 1.3 and of XML Encryption (section 5.7), which ODF refers to. */
const ALGORITHMS: Record<string, OdfProtectionKey['algorithm']> = {
	'http://www.w3.org/2000/09/xmldsig#sha1': 'SHA-1',
	'http://www.w3.org/2000/09/xmldsig#sha256': 'SHA-256',
	'http://www.w3.org/2001/04/xmlenc#sha256': 'SHA-256',
};
const SIZES = { 'SHA-1': 20, 'SHA-256': 32 } as const;

/** The digest of a sheet; undefined for another procedure or a value of the wrong length. */
export function readProtectionKey(
	key: string,
	iri: string | null | undefined,
): OdfProtectionKey | undefined {
	const algorithm = iri ? (Object.hasOwn(ALGORITHMS, iri) ? ALGORITHMS[iri] : undefined) : 'SHA-1';
	const text = key.trim();
	if (!algorithm || text.length > 64) return undefined;
	return decodeBase64(text)?.length === SIZES[algorithm] ? { algorithm, key: text } : undefined;
}

export function protectionKeyAttrs(odfKey: OdfProtectionKey | undefined): string {
	if (!odfKey) return '';
	const iri = `http://www.w3.org/2000/09/xmldsig#${odfKey.algorithm === 'SHA-1' ? 'sha1' : 'sha256'}`;
	return ` table:protection-key="${esc(odfKey.key)}" table:protection-key-digest-algorithm="${iri}"`;
}
