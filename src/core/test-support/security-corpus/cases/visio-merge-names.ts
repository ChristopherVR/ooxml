import JSZip from 'jszip';

import { mergeDrawingSnapshots } from '../../../visio/collab/merge-snapshots';
import { fixture, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

// A page that both versions added under one name gets the next free number. Counting on from a
// number past what a double holds exactly never reached another name, and finding a number after a
// run of digits took time growing with the square of its length.

async function drawing(...names: string[]): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(
		await fixture({
			pages: ['Page 1', ...names].map((_, at) => ({
				id: String(at),
				contents: `<Shapes>${shape('1')}</Shapes>`,
			})),
		}),
	);
	const path = 'visio/pages/pages.xml';
	let xml = await zip.file(path)!.async('string');
	for (const [at, name] of names.entries())
		xml = xml.replace(`Name="Page ${at + 2}"`, `Name="${name}"`);
	zip.file(path, xml);
	return zip.generateAsync({ type: 'uint8array' });
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'a page name that ends in a huge number does not keep a merge counting',
		limits: { ms: 6_000, heapMb: 256 },
		async run() {
			const digits = `${'1'.repeat(100_000)}x`;
			const names = ['P99999999999999999999', digits];
			const result = await mergeDrawingSnapshots(
				await drawing(),
				await drawing(...names, 'Mine'),
				await drawing(...names, 'P100000000000000000000'),
			);
			return { status: result.status };
		},
		expected: { status: 'merged' },
	},
];
