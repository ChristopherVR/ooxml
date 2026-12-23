/** Verification of `SignatureValue` over the canonical `SignedInfo`. Platform-neutral. */

import { decodeBase64 } from '../../../digest/index';
import { ECDSA_SHA256, ECDSA_SHA384 } from '../constants';
import { canonicalize } from './c14n';
import type { XmlSignature } from './document';
import { verifyEcdsa } from './ecdsa';
import { SIGNATURE_LIMITS } from './limits';
import { verifyRsaPkcs1 } from './rsa';
import { readCertificateBase64, type CertificateFields } from './x509';

/**
 * The outcome of checking `SignatureValue`. `canonicalSignedInfo` is exactly the text the signer
 * signed: it exists only on success, and references are read from it and nowhere else.
 * `not-checked` means the signature uses a method or key type this verifier does not implement, so
 * it says nothing about the signature either way.
 */
export type SignedInfoVerification =
	| { status: 'verified'; canonicalSignedInfo: string; signerCertificate: string }
	| { status: 'invalid' | 'not-checked' };

type Verifier = (message: Uint8Array, signature: Uint8Array) => boolean;

/** How a signature method checks with a certificate; undefined when its key is of another kind. */
type SignatureMethod = (certificate: CertificateFields) => Verifier | undefined;

const rsa =
	(hash: string): SignatureMethod =>
	({ rsaPublicKey: key }) =>
		key && ((message, signature) => verifyRsaPkcs1(key, hash, message, signature));

const ecdsa =
	(hash: string): SignatureMethod =>
	({ ecPublicKey: key }) =>
		key && ((message, signature) => verifyEcdsa(key, hash, message, signature));

const SIGNATURE_METHODS: ReadonlyMap<string, SignatureMethod> = new Map([
	['http://www.w3.org/2000/09/xmldsig#rsa-sha1', rsa('SHA-1')],
	['http://www.w3.org/2001/04/xmldsig-more#rsa-sha256', rsa('SHA-256')],
	['http://www.w3.org/2001/04/xmldsig-more#rsa-sha384', rsa('SHA-384')],
	['http://www.w3.org/2001/04/xmldsig-more#rsa-sha512', rsa('SHA-512')],
	[ECDSA_SHA256, ecdsa('SHA-256')],
	[ECDSA_SHA384, ecdsa('SHA-384')],
]);

/**
 * Verify `SignatureValue` over the canonical `SignedInfo`. The signer is whichever `KeyInfo`
 * certificate verifies it; `KeyInfo` is unsigned, so its order proves nothing. At most
 * `SIGNATURE_LIMITS.maxCertificatesTried` keys are tried; a signature none of them verifies while
 * more remain untried is `not-checked`, not `invalid`.
 */
export function verifySignedInfo(signature: XmlSignature): SignedInfoVerification {
	const method = SIGNATURE_METHODS.get(signature.signatureMethod);
	// The method only selects among keys: what a key is, its certificate says.
	const keys = signature.certificates.flatMap((certificate) => {
		const fields = method && readCertificateBase64(certificate);
		const verify = fields && method(fields);
		return verify ? [{ certificate, verify }] : [];
	});
	if (keys.length === 0) return { status: 'not-checked' };
	const tried = keys.slice(0, SIGNATURE_LIMITS.maxCertificatesTried);
	const signatureValue = decodeBase64(signature.signatureValueBase64);
	if (!signatureValue || signatureValue.length === 0) return { status: 'invalid' };
	let canonicalSignedInfo: string;
	try {
		canonicalSignedInfo = canonicalize(signature.signedInfo, signature.canonicalizationMethod);
	} catch {
		return { status: 'invalid' };
	}
	const message = new TextEncoder().encode(canonicalSignedInfo);
	const signer = tried.find(({ verify }) => verify(message, signatureValue));
	if (signer)
		return { status: 'verified', canonicalSignedInfo, signerCertificate: signer.certificate };
	return { status: tried.length < keys.length ? 'not-checked' : 'invalid' };
}
