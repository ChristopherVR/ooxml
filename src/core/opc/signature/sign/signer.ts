/**
 * The host's signing key. The library never reads a certificate store or a private key itself: a
 * host supplies the certificate and a function that signs bytes (Web Crypto with a key the user
 * imported, a hardware token, a signing server). Everything else in the signature is built here.
 */
export interface PackageSigner {
	/**
	 * The signer's X.509 certificate, DER encoded. Its key decides how the document is signed: an
	 * RSA key (2048 bits or more is expected), or an ECDSA key on the curve P-256 or P-384.
	 */
	certificate(): Uint8Array | Promise<Uint8Array>;
	/**
	 * The signature over `data`, the canonical `SignedInfo`. Reject to cancel signing.
	 *
	 * - RSA key: RSASSA-PKCS1-v1_5 with SHA-256 (`rsa-sha256` in XML-DSig).
	 * - P-256 key: ECDSA with SHA-256 (`ecdsa-sha256`); P-384 key: ECDSA with SHA-384
	 *   (`ecdsa-sha384`). Both return `r` and `s` after each other, 64 or 96 bytes, as Web Crypto
	 *   does, not the DER form of OpenSSL and most hardware tokens.
	 */
	sign(data: Uint8Array): Promise<Uint8Array>;
	/** Shown in the Sign dialog: whose certificate this is (`Signing as ...`). */
	readonly label?: string;
}

/**
 * A {@link PackageSigner} over a Web Crypto private key and its certificate, for hosts that import
 * the user's key (from a PKCS #8 file the user chooses, say): an RSASSA-PKCS1-v1_5 key with SHA-256,
 * or an ECDSA key on P-256 or P-384.
 */
export function webCryptoPackageSigner(
	privateKey: CryptoKey,
	certificateDer: Uint8Array,
	label?: string,
): PackageSigner {
	const { name, namedCurve } = privateKey.algorithm as EcKeyAlgorithm;
	const algorithm =
		name === 'ECDSA'
			? { name, hash: namedCurve === 'P-384' ? 'SHA-384' : 'SHA-256' }
			: { name: 'RSASSA-PKCS1-v1_5' };
	return {
		certificate: () => certificateDer,
		async sign(data) {
			const buffer = new ArrayBuffer(data.byteLength);
			new Uint8Array(buffer).set(data);
			return new Uint8Array(await globalThis.crypto.subtle.sign(algorithm, privateKey, buffer));
		},
		...(label ? { label } : {}),
	};
}
