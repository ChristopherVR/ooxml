import { beforeEach, describe, expect, it, vi } from 'vitest';

import { signPackage } from '../../opc/signature/sign/sign-package';
import { ecParty, ecSigner } from '../../opc/signature/test-support/ec';
import {
	createManifestReferences,
	createOfficeSignatureXml,
	createTestPackage,
	createTestParty,
	withSignature,
} from '../test-support/signature-package';
import { inspectPptxDigitalSignatures } from './inspection';
import { evaluateCertificateRevocation } from './ocsp';

vi.mock('./ocsp', async (original) => ({
	...(await original<typeof import('./ocsp')>()),
	evaluateCertificateRevocation: vi.fn(async () => ({
		status: 'good',
		checkedOcspUrls: ['http://ocsp.example/'],
		checkedCrlUrls: [],
	})),
}));

/** A deck whose signature value verifies, so inspection goes on to the revocation check. */
async function signedDeck(signer = createTestParty({ name: 'Signer' })): Promise<Uint8Array> {
	const zip = createTestPackage();
	await withSignature(
		zip,
		createOfficeSignatureXml({ signer, manifestReferences: await createManifestReferences(zip) }),
	);
	return zip.generateAsync({ type: 'uint8array' });
}

describe('revocation checking during signature inspection', () => {
	beforeEach(() => vi.mocked(evaluateCertificateRevocation).mockClear());

	it('asks the responder by default', async () => {
		const report = await inspectPptxDigitalSignatures(await signedDeck());
		expect(evaluateCertificateRevocation).toHaveBeenCalledTimes(1);
		expect(report.details?.[0]?.certificateRevocationStatus).toBe('good');
	});

	it('asks about an ECDSA certificate only when told to', async () => {
		const deck = await createTestPackage().generateAsync({ type: 'uint8array' });
		const signed = await signPackage(deck, await ecSigner(ecParty('P-256'), 'P-256'));
		const quiet = await inspectPptxDigitalSignatures(signed);
		expect(evaluateCertificateRevocation).not.toHaveBeenCalled();
		expect(quiet.details?.[0]?.certificateRevocationStatus).toBe('not-checked');
		const asked = await inspectPptxDigitalSignatures(signed, { checkRevocation: true });
		expect(evaluateCertificateRevocation).toHaveBeenCalledTimes(1);
		expect(asked.details?.[0]?.certificateRevocationStatus).toBe('good');
	});

	it('asks nothing when the signature lacks the certificate of the issuer', async () => {
		const issuer = createTestParty({ name: 'Issuer', ca: true });
		const deck = await signedDeck(createTestParty({ name: 'Signer', issuer }));
		await inspectPptxDigitalSignatures(deck);
		expect(evaluateCertificateRevocation).not.toHaveBeenCalled();
		// Told to ask, it has no issuer to name, and makes no request.
		await inspectPptxDigitalSignatures(deck, { checkRevocation: true });
		expect(vi.mocked(evaluateCertificateRevocation).mock.calls[0]?.[1]).toBeUndefined();
	});

	it('makes no request with checkRevocation false', async () => {
		const report = await inspectPptxDigitalSignatures(await signedDeck(), {
			checkRevocation: false,
		});
		expect(evaluateCertificateRevocation).not.toHaveBeenCalled();
		expect(report.details?.[0]?.certificateRevocationStatus).toBe('not-checked');
	});
});
