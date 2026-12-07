import { verifyPackageSignatures } from '../../../opc/signature/verify/inspect';
import {
	createManifestReferences,
	createOfficeSignatureXml,
	createTestPackage,
	createTestParty,
	withSignature,
} from '../../../pptx/test-support/signature-package';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'an unrecognized reference digest is reported as unsupported',
		limits: { ms: 5_000, heapMb: 128 },
		async run() {
			const zip = createTestPackage();
			const standard = await createManifestReferences(zip);
			const manifestReferences = standard.map((reference, index) =>
				index === standard.length - 1
					? reference.replace(/(<DigestMethod Algorithm=")[^"]+"/u, '$1urn:example:future-digest"')
					: reference,
			);
			const signature = createOfficeSignatureXml({
				signer: createTestParty({ name: 'Fixture Signer' }),
				manifestReferences,
			});
			const inspection = await verifyPackageSignatures(await withSignature(zip, signature));
			const statuses = inspection.details?.[0]?.referenceChecks.map(
				({ digestStatus }) => digestStatus,
			);
			return {
				verifiedReference: statuses?.includes('verified'),
				unsupportedReferences: statuses?.filter((status) => status === 'unsupported-algorithm')
					.length,
			};
		},
		expected: { verifiedReference: true, unsupportedReferences: 1 },
	},
];
