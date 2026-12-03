import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PptxHandler } from '../index';
import { exportPptxPdf } from './index';

async function spans(name: string) {
	const source = await readFile(new URL(`./__fixtures__/issue-690/${name}.pptx`, import.meta.url));
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(source).buffer);
		const { bytes, report } = await exportPptxPdf(data);
		expect(report.omitted).toEqual([]);
		return (await (await openPdf(bytes)).page(0)).spans;
	} finally {
		handler.dispose();
	}
}

// PowerPoint 16 Save as PDF: the value-axis labels sit at the low (nextTo, low) or high (high)
// end of the category axis, and a maxMin category axis swaps the ends.
it.each([
	['bar-high-maxmin', 'y', 279.4],
	['bar-high-minmax', 'y', 50.9],
	['bar-nextto-maxmin', 'y', 50.9],
	['bar-low-maxmin', 'y', 50.9],
	['col-high-maxmin', 'x', 42.5],
	['col-high-minmax', 'x', 436],
] as const)(
	'places the value-axis labels of %s like PowerPoint (#690)',
	async (name, axis, expected) => {
		const page = await spans(name);
		const label = page.find(({ text }) => text === '100%');
		expect(label).toBeDefined();
		expect(Math.abs((label?.[axis] ?? 0) - expected)).toBeLessThan(7);
	},
);

it('keeps the bars in place when maxMin high labels move to the bottom (#690)', async () => {
	const page = await spans('bar-high-maxmin');
	// PowerPoint: Alpha 86.4, Bravo 158.8, Charlie 231.3.
	expect(page.find(({ text }) => text === 'Alpha')?.y).toBeCloseTo(86.4, 0);
	expect(page.find(({ text }) => text === 'Charlie')?.y).toBeCloseTo(231.3, -0.5);
});

it('moves the plot left for column value labels on the right (#690)', async () => {
	const page = await spans('col-high-minmax');
	// PowerPoint: Alpha 97.6, Charlie 348.2.
	expect(Math.abs((page.find(({ text }) => text === 'Alpha')?.x ?? 0) - 97.6)).toBeLessThan(1.5);
	expect(Math.abs((page.find(({ text }) => text === 'Charlie')?.x ?? 0) - 348.2)).toBeLessThan(1.5);
});
