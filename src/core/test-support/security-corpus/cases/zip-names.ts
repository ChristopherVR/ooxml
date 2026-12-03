import { deflateRawSync } from 'node:zlib';

import { lyingZipOf } from '../../../opc/__fixtures__/lying-zip';
import { oddZipOf } from '../../../opc/__fixtures__/odd-zip';
import { signedSizeZip } from '../../../opc/__fixtures__/signed-offset-zip';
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

async function outcome(
	names: readonly string[],
	bytes: Uint8Array = zipOfNames(names),
): Promise<unknown> {
	try {
		await openZip(bytes, { label: 'DOCX' });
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
	{
		name: 'a repeated part name is still refused when data is prepended to the zip',
		limits: { ms: 5_000, heapMb: 128 },
		run: () =>
			outcome(
				[],
				oddZipOf(
					[
						{ name: 'a.xml', text: 'FIRST' },
						{ name: 'a.xml', text: 'SECOND' },
					],
					{ prepend: 1 },
				),
			),
		expected: 'ZIP_BOMB:partName',
	},
	{
		name: 'a repeated part name is still refused behind 70 KB of trailing data',
		limits: { ms: 5_000, heapMb: 128 },
		run: () =>
			outcome(
				[],
				oddZipOf(
					[
						{ name: 'a.xml', text: 'FIRST' },
						{ name: 'a.xml', text: 'SECOND' },
					],
					{ trailing: 70_000 },
				),
			),
		expected: 'ZIP_BOMB:partName',
	},
	{
		name: 'a repeated part name is still refused in a zip64 directory',
		limits: { ms: 5_000, heapMb: 128 },
		run: () =>
			outcome(
				[],
				oddZipOf(
					[
						{ name: 'a.xml', text: 'FIRST' },
						{ name: 'a.xml', text: 'SECOND' },
					],
					{ zip64: true },
				),
			),
		expected: 'ZIP_BOMB:partName',
	},
	{
		name: 'two entries named alike through a Unicode Path field are refused',
		limits: { ms: 5_000, heapMb: 128 },
		run: () =>
			outcome(
				[],
				oddZipOf(
					[
						{ name: 'a.xml', text: 'FIRST' },
						{ name: 'b.xml', text: 'SECOND', unicodePath: 'a.xml' },
					],
					{},
				),
			),
		expected: 'ZIP_BOMB:partName',
	},
	{
		name: 'a directory size read signed by the reader cannot hide a repeated part name',
		limits: { ms: 5_000, heapMb: 128 },
		run: () => outcome([], signedSizeZip()),
		expected: 'ZIP_BOMB:partName',
	},
];
