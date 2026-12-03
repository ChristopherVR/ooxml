import { deflateRawSync } from 'node:zlib';

import { lyingZipOf } from '../../../opc/__fixtures__/lying-zip';
import { openZip } from '../../../opc/zip-limits';
import type { SecurityCase } from '../case';

/** A zip whose central directory lists `names` in order, each holding its index as text. */
function zipOfNames(names: readonly string[]): Uint8Array {
	return lyingZipOf(
		names.map((name, index) => ({
			name,
			data: deflateRawSync(Buffer.from(`part ${index}`)),
			declared: `part ${index}`.length,
		})),
	);
}

async function outcome(names: readonly string[]): Promise<unknown> {
	try {
		await openZip(zipOfNames(names), { label: 'DOCX' });
		return 'opened';
	} catch (error) {
		const failure = error as { code?: string; kind?: string };
		return `${failure.code}:${failure.kind}`;
	}
}

// JSZip keeps one entry per name, so a package that listed a part twice, or listed names that OPC
// treats as one part, let one reader see the first part and another the last.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a package that lists one part name twice is refused, not read as its last entry',
		limits: { ms: 5_000, heapMb: 128 },
		run: () => outcome(['word/document.xml', 'word/document.xml']),
		expected: 'ZIP_BOMB:partName',
	},
	{
		name: 'part names that differ only by ASCII case are refused as one part',
		limits: { ms: 5_000, heapMb: 128 },
		run: () => outcome(['word/document.xml', 'WORD/Document.XML']),
		expected: 'ZIP_BOMB:partName',
	},
];
