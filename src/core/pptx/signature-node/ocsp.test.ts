import crypto from 'node:crypto';

import forge from 'node-forge';
import { describe, expect, it } from 'vitest';

import { ecParty } from '../../opc/signature/test-support/ec';
import { createTestParty } from '../test-support/signature-package';
import { buildOcspRequestDer, hasRsaKeys } from './ocsp';

const sha1 = (bytes: Uint8Array) => crypto.createHash('sha1').update(bytes).digest('hex');
const pemOf = (der: Uint8Array) => new crypto.X509Certificate(der).toString();

/** The name hash, key hash and serial number of the one `CertID` in a request. */
function certificateId(request: Buffer) {
	let node = forge.asn1.fromDer(request.toString('latin1'));
	// OCSPRequest > TBSRequest > requestList > Request > CertID.
	for (let depth = 0; depth < 4; depth++) node = (node.value as forge.asn1.Asn1[])[0]!;
	return (node.value as forge.asn1.Asn1[])
		.slice(1)
		.map((value) => forge.util.bytesToHex(value.value as string));
}

describe('the OCSP request', () => {
	const root = createTestParty({ name: 'Root', ca: true });
	const leaf = createTestParty({ name: 'Leaf', issuer: root });

	it('names an RSA certificate by its issuer name, issuer key and serial number', () => {
		const [name, key, serial] = certificateId(buildOcspRequestDer(leaf.certPem, root.certPem)!);
		const subject = forge.asn1.toDer(forge.pki.distinguishedNameToAsn1(root.cert.subject));
		expect(name).toBe(sha1(Buffer.from(subject.getBytes(), 'latin1')));
		expect(key).toBe(
			forge.pki.getPublicKeyFingerprint(root.cert.publicKey as forge.pki.rsa.PublicKey, {
				encoding: 'hex',
			}),
		);
		expect(BigInt(`0x${serial}`)).toBe(BigInt(`0x${leaf.cert.serialNumber}`));
	});

	it.each(['P-256', 'P-521'] as const)(
		'names an ECDSA certificate (%s) in the same way',
		(curve) => {
			const { certificate, spki } = ecParty(curve);
			const pem = pemOf(certificate);
			const [name, key, serial] = certificateId(buildOcspRequestDer(pem, pem)!);
			// The test certificate's name holds one UTF8String common name.
			const text = Buffer.from('OOXML Test EC Signer');
			const start = Buffer.from(certificate).indexOf(text) - 13;
			expect(name).toBe(sha1(certificate.subarray(start, start + 13 + text.length)));
			expect(key).toBe(sha1(spki.subarray(spki.length - (curve === 'P-256' ? 65 : 133))));
			expect(serial).toBe('1f');
		},
	);

	it('is not built from something that is not a certificate', () => {
		expect(buildOcspRequestDer('nothing', root.certPem)).toBeUndefined();
		expect(
			buildOcspRequestDer(leaf.certPem, root.certPem.replace(/MII.{40}/u, 'MIIC')),
		).toBeUndefined();
	});

	it('knows which certificates hold RSA keys', () => {
		const ec = pemOf(ecParty('P-256').certificate);
		expect(hasRsaKeys(leaf.certPem, root.certPem)).toBe(true);
		expect(hasRsaKeys(leaf.certPem, ec)).toBe(false);
		expect(hasRsaKeys(leaf.certPem, undefined)).toBe(false);
		expect(hasRsaKeys('nothing')).toBe(false);
	});
});
