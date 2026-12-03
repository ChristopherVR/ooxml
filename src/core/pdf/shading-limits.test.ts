import { describe, expect, it } from 'vitest';
import { PdfDocument } from './document';
import { openPdf } from './index';
import { readPdfShading } from './shading';
import { hugeArrayShadingPdf, sharedFunctionShadingsPdf } from './test-support/shared-image-pdf';
import { cyclicFunctionPdf, manyStopsPdf, paddedPatternPdf } from './test-support/hostile-pdf';

async function shadingOf(bytes: Uint8Array) {
	const document = await PdfDocument.open(bytes);
	const shadings = await document.dict(document.pages[0]!.resources.get('Shading'));
	return readPdfShading(document, shadings?.get('S1'), [1, 0, 0, 1, 0, 0], [1, 0, 0, 1, 0, 0]);
}

describe('shading and pattern work limits', () => {
	it('ends a stitching function that lists itself', async () => {
		expect(await shadingOf(cyclicFunctionPdf())).toBeUndefined();
	});

	it('keeps a bounded number of stops for a stitching function of many pieces', async () => {
		const gradient = await shadingOf(manyStopsPdf(5000));
		expect(gradient?.stops.length).toBeGreaterThan(2);
		expect(gradient!.stops.length).toBeLessThanOrEqual(260);
	});

	it('still reads an ordinary stitched gradient with its stops', async () => {
		expect((await shadingOf(manyStopsPdf(8)))?.stops).toHaveLength(9);
	});

	it('inflates a tiling pattern once however often the page sets it', async () => {
		const once = await openPdf(paddedPatternPdf(1, 1024 * 1024));
		const many = await openPdf(paddedPatternPdf(50, 1024 * 1024));
		expect((await many.page(0)).rules).toHaveLength(50);
		expect((await once.page(0)).rules).toHaveLength(1);
		const document = await PdfDocument.open(paddedPatternPdf(50, 1024 * 1024));
		const before = document.work.bytesLeft;
		const { ContentReader } = await import('./content');
		const reader = new ContentReader(document, [1, 0, 0, 1, 0, 0], false);
		const page = document.pages[0]!;
		await reader.run(
			new TextEncoder().encode('/Pattern cs ' + '/P1 scn 0 0 10 10 re f '.repeat(50)),
			page.resources,
			[1, 0, 0, 1, 0, 0],
		);
		const spent = before - document.work.bytesLeft;
		expect(spent).toBeLessThan(3 * 1024 * 1024);
	});
});

describe('shading functions shared by many shadings', () => {
	it('reads one function once however many shadings name it', async () => {
		const document = await PdfDocument.open(sharedFunctionShadingsPdf(100));
		const shadings = await document.dict(document.pages[0]!.resources.get('Shading'));
		const before = document.work.tokensLeft;
		const first = await readPdfShading(
			document,
			shadings?.get('S0'),
			[1, 0, 0, 1, 0, 0],
			[1, 0, 0, 1, 0, 0],
		);
		const once = before - document.work.tokensLeft;
		for (let k = 1; k < 100; k++)
			await readPdfShading(
				document,
				shadings?.get(`S${k}`),
				[1, 0, 0, 1, 0, 0],
				[1, 0, 0, 1, 0, 0],
			);
		// The other 99 shadings cost nothing more than resolving their function.
		expect(before - document.work.tokensLeft).toBe(once);
		expect(first?.stops.length ?? 0).toBeLessThanOrEqual(260);
	});

	it('reads at most two Domain and a component count of C0 and C1 entries', async () => {
		const document = await PdfDocument.open(hugeArrayShadingPdf(200_000));
		const shadings = await document.dict(document.pages[0]!.resources.get('Shading'));
		const before = document.work.tokensLeft;
		await readPdfShading(document, shadings?.get('S1'), [1, 0, 0, 1, 0, 0], [1, 0, 0, 1, 0, 0]);
		expect(before - document.work.tokensLeft).toBeLessThan(100_000);
	});
});
