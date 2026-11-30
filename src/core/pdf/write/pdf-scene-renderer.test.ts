import { expect, it } from 'vitest';
import { openPdf } from '../index';
import { IDENTITY } from './pdf-raster';
import { parseSvgMarkup } from './pdf-svg-dom';
import { renderPdfSlideScene } from './pdf-scene-renderer';
import type { PdfSceneItem } from './pdf-scene-model';
import { buildVectorPdf, PdfVectorPage } from './pdf-vector';

it('paints the same text and drawing from measured items or authored SVG', async () => {
	const d = 'M 8 8 L 48 8 L 28 28 Z';
	const image = { width: 1, height: 1, data: new Uint8Array([0, 200, 0]) };
	const svg = await parseSvgMarkup(
		`<svg xmlns="http://www.w3.org/2000/svg"><path d="${d}" fill="#ff0000" />
		<text x="10" y="40" font-family="Arial" font-size="12">Same slide</text>
		<image x="12" y="48" width="10" height="15" href="sample" /></svg>`,
	);
	if (!svg) throw new Error('Expected a valid SVG');
	const base = { matrix: IDENTITY, clips: [], alpha: 1 };
	const measured: PdfSceneItem[] = [
		{ ...base, kind: 'path', d, fill: { r: 1, g: 0, b: 0, a: 1 } },
		{
			...base,
			kind: 'text',
			text: 'Same slide',
			family: 'Arial',
			size: 12,
			width: 0,
			x: 10,
			baseline: 40,
			bold: false,
			italic: false,
			color: { r: 0, g: 0, b: 0, a: 1 },
		},
		{ ...base, kind: 'image', x: 12, y: 48, width: 10, height: 15, image },
	];
	const authored: PdfSceneItem[] = [
		{
			...base,
			kind: 'svg',
			svg,
			images: new Map([['sample', image]]),
			omitUnsupportedLayers: true,
		},
	];
	async function extract(items: PdfSceneItem[]) {
		const page = new PdfVectorPage(100, 100);
		page.concat([1, 0, 0, -1, 0, 100]);
		const report = renderPdfSlideScene(page, { items });
		expect(report.omitted).toEqual([]);
		const pdf = await openPdf(buildVectorPdf([page]));
		const { spans, paths, images } = await pdf.page(0, { images: true });
		return { spans, paths, images };
	}
	const one = await extract(measured);
	expect(one.spans.map(({ text }) => text)).toEqual(['Same slide']);
	expect(one.paths).toHaveLength(1);
	expect(one.images).toHaveLength(1);
	expect(await extract(authored)).toEqual(one);
});
