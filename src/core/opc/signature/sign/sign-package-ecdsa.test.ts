import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument } from '../../../docx/model';
import { saveDocx } from '../../../docx/save';
import { ecParty, ecSigner } from '../test-support/ec';
import {
	signForTest,
	tamperSignedPart,
	withKeyInfoCertificates,
	withSignatureMethod,
} from '../test-support/sign';
import { verifyPackageSignatures, verifySignedPackage } from '../verify/inspect';
import { signPackage } from './sign-package';

const base64 = (bytes: Uint8Array) => Buffer.from(bytes).toString('base64');
const METHOD = 'http://www.w3.org/2001/04/xmldsig-more#';

async function signedWith(curve: 'P-256' | 'P-384', party = ecParty(curve)) {
	return signPackage(await saveDocx(createDocument()), await ecSigner(party, curve));
}

const valueStatus = async (bytes: Uint8Array) =>
	(await verifyPackageSignatures(bytes)).details?.[0]?.signatureValueStatus;

describe('signPackage with an ECDSA key', () => {
	it.each([
		['P-256', 'ecdsa-sha256', 64],
		['P-384', 'ecdsa-sha384', 96],
	] as const)('signs with a %s key so the verifier accepts it', async (curve, method, size) => {
		const signed = await signedWith(curve);
		const summary = await verifySignedPackage(signed);
		expect(summary.state).toBe('verified-untrusted');
		expect(summary.signatures[0]?.signer).toBe('CN=OOXML Test EC Signer');
		const xml = await (
			await JSZip.loadAsync(signed)
		)
			.file('_xmlsignatures/sig1.xml')!
			.async('string');
		expect(xml).toContain(`<SignatureMethod Algorithm="${METHOD}${method}"/>`);
		const value = /<SignatureValue>([^<]+)</u.exec(xml)![1]!;
		expect(Buffer.from(value, 'base64')).toHaveLength(size);
	});

	it('reports a part changed after signing', async () => {
		const tampered = await tamperSignedPart(await signedWith('P-256'), 'word/document.xml');
		expect((await verifySignedPackage(tampered)).state).toBe('invalid');
	});

	it('signs beside an RSA signature, and both stay valid', async () => {
		const once = await signForTest(await saveDocx(createDocument()));
		const twice = await signPackage(once, await ecSigner(ecParty('P-384'), 'P-384'));
		const { signatures } = await verifySignedPackage(twice);
		expect(signatures.map((entry) => entry.state)).toEqual([
			'verified-untrusted',
			'verified-untrusted',
		]);
	});

	it('refuses a key it cannot name and a signature in the DER form', async () => {
		const other = ecParty('P-521');
		const bytes = await saveDocx(createDocument());
		await expect(
			signPackage(bytes, {
				certificate: () => other.certificate,
				sign: async () => new Uint8Array(132),
			}),
		).rejects.toThrow(/no RSA, ECDSA P-256 or ECDSA P-384 key/u);
		await expect(
			signPackage(bytes, {
				certificate: () => ecParty('P-256').certificate,
				sign: async () => new Uint8Array(70).fill(0x30),
			}),
		).rejects.toThrow(/does not verify/u);
	});
});

describe('the key type of a signature', () => {
	it('comes from the certificate, not from the method the file names', async () => {
		const ecSigned = await signedWith('P-256');
		// The method asks for a kind of key no certificate has: verified neither way.
		expect(await valueStatus(await withSignatureMethod(ecSigned, `${METHOD}rsa-sha256`))).toBe(
			'not-checked',
		);
		const rsaSigned = await signForTest(await saveDocx(createDocument()));
		const claimed = await withSignatureMethod(rsaSigned, `${METHOD}ecdsa-sha256`);
		expect(await valueStatus(claimed)).toBe('not-checked');
		// With an ECDSA certificate put beside it, the RSA value is checked as ECDSA and refused.
		const swapped = await withKeyInfoCertificates(claimed, [base64(ecParty('P-256').certificate)]);
		expect(await valueStatus(swapped)).toBe('invalid');
	});

	it('refuses another signer certificate and another ECDSA method', async () => {
		const signed = await signedWith('P-256');
		const other = await withKeyInfoCertificates(signed, [base64(ecParty('P-256').certificate)]);
		expect(await valueStatus(other)).toBe('invalid');
		const method = await withSignatureMethod(signed, `${METHOD}ecdsa-sha384`);
		expect(await valueStatus(method)).toBe('invalid');
	});
});
