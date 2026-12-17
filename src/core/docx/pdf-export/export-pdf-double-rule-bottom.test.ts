import { inflateSync } from 'node:zlib';
import { expect, it } from 'vitest';
import {
	createDocument,
	eighthPoints,
	twips,
	type DocumentModel,
	type Paragraph,
	type TableBorderSide,
} from '../index';
import { createFakeMeasurer, layoutDocumentModel } from '../layout/index';
import { exportDocxPdf } from './export-pdf';

const paragraph = (id: string): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text: 'Text' }],
	spacingBeforeTwips: twips(0),
	spacingAfterTwips: twips(0),
});
const double: TableBorderSide = {
	style: 'double',
	sizeEighthPoints: eighthPoints(12),
	color: '0000FF',
};

/** The `x y w h` of every rectangle painted in blue (`0 0 1 rg`), in layout pixels. */
async function blueRects(model: DocumentModel): Promise<number[][]> {
	const { bytes } = await exportDocxPdf(model, { measurer: createFakeMeasurer() });
	const raw = Buffer.from(bytes).toString('latin1');
	const rects: number[][] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (!/\/Filter \/FlateDecode/.test(match[1]!) || /\/Subtype \/Image/.test(match[1]!)) continue;
		const lines = inflateSync(bytes.subarray(start, start + length))
			.toString('latin1')
			.split('\n');
		lines.forEach((line, index) => {
			if (line === '0 0 1 rg' && lines[index + 1]?.endsWith(' re'))
				rects.push(lines[index + 1]!.split(' ').slice(0, 4).map(Number));
		});
	}
	return rects;
}

it('starts an outer bottom double rule where it did before rows reserved its nominal width', async () => {
	// One row 20 pt high with a 4.5 pt (sz 12) double below: the row now reserves the nominal
	// 4.5 pt instead of the 4.32 pt of its floored bands (2228), but the bands still start right
	// below the row's 20 pt, at the same place as before that change.
	const model: DocumentModel = {
		...createDocument(),
		blocks: [
			{
				type: 'table',
				id: 'table',
				grid: [twips(3000)],
				layout: 'fixed',
				rowProperties: [{ heightTwips: twips(400) }],
				rows: [[{ paragraphs: [paragraph('cell')], borders: { bottom: double } }]],
			},
			paragraph('after'),
		],
	};
	const table = layoutDocumentModel(model, createFakeMeasurer()).pages[0]?.columns[0]?.blocks[0];
	if (table?.kind !== 'table') throw new Error('Expected a table');
	expect(table.heightPx * 0.75).toBeCloseTo(24.5, 5);
	// Before: 96 px (the 1 in top margin) + 26.67 px; the bands are 1.44 pt (1.92 px) apart.
	expect(await blueRects(model)).toEqual([
		[88.8, 122.666667, 200, 1.92],
		[88.8, 126.506667, 200, 1.92],
	]);
});
