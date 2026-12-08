import { detectDocumentFormat } from '../../../docx/load/detect';
import { ODF_OFFICE } from '../../../docx/load/odf-mimetype';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'quoted root metadata stays bounded during flat text format detection',
		limits: { ms: 2_000, heapMb: 64 },
		run() {
			const metadata = Array.from(
				{ length: 24 },
				(_, index) => `meta:label${index} = 'Report ${index} > overview'`,
			).join(' ');
			const xml = `<?xml version="1.0"?>
<office:document xmlns:office="${ODF_OFFICE}" xmlns:meta="urn:example:metadata"
	${metadata} office:mimetype="application/vnd.oasis.opendocument.text">
	<office:body><office:text/></office:body>
</office:document>`;
			return { format: detectDocumentFormat(new TextEncoder().encode(xml)) };
		},
		expected: { format: 'fodt' },
	},
];
