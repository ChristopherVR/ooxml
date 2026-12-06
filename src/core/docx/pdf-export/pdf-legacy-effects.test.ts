import { expect, it } from 'vitest';
import { legacyEffectLayers } from './pdf-legacy-effects';

const pt = (value: number) => (value * 4) / 3;
const close = (layers: ReturnType<typeof legacyEffectLayers>) =>
	layers.map((layer) => ({
		...layer,
		dxPx: Math.round((layer.dxPx * 3000) / 4) / 1000,
		dyPx: Math.round((layer.dyPx * 3000) / 4) / 1000,
	}));

it('offsets the shadow by a 24th of the size on 1/600 inch steps, as Word 16 PDF does', () => {
	// Word 16 PDF, Arial: 0.36 pt at 8 pt, 0.48 at 11, 1.2 at 28, 2.28 at 56, 3.96 at 96.
	for (const [size, offset] of [
		[8, 0.36],
		[11, 0.48],
		[28, 1.2],
		[56, 2.28],
		[96, 3.96],
	] as const)
		expect(close(legacyEffectLayers({ shadow: true }, pt(size)))[0]).toEqual({
			dxPx: offset,
			dyPx: offset,
			fill: '#c0c0c0',
		});
});

it('draws emboss and engrave as three copies 0.96 pt apart at every size', () => {
	expect(close(legacyEffectLayers({ emboss: true }, pt(11)))).toEqual([
		{ dxPx: 0, dyPx: 0, fill: '#999999' },
		{ dxPx: -1.92, dyPx: -1.92, fill: '#000000' },
		{ dxPx: -0.96, dyPx: -0.96 },
	]);
	expect(close(legacyEffectLayers({ imprint: true }, pt(96)))).toEqual([
		{ dxPx: 1.92, dyPx: 1.92, fill: '#000000' },
		{ dxPx: 0, dyPx: 0, fill: '#999999' },
		{ dxPx: 0.96, dyPx: 0.96 },
	]);
});

it('strokes outlined text, filled white over a shadow', () => {
	expect(legacyEffectLayers({ outline: true }, 20)).toEqual([{ dxPx: 0, dyPx: 0, outlined: true }]);
	expect(legacyEffectLayers({ outline: true, shadow: true }, 20).at(-1)).toEqual({
		dxPx: 0,
		dyPx: 0,
		outlined: true,
		fill: '#ffffff',
	});
});

async function pageContent(body: string): Promise<string> {
	const { inflateSync } = await import('node:zlib');
	const { loadDocx } = await import('../index');
	const { createFakeMeasurer } = await import('../layout/index');
	const { exportDocxPdf } = await import('./export-pdf');
	const { wordPackage } = await import('../test-support/styles-numbering-fixture');
	const { model } = await loadDocx(await wordPackage({ body }));
	const { bytes } = await exportDocxPdf(model, { measurer: createFakeMeasurer() });
	const raw = Buffer.from(bytes).toString('latin1');
	return [...raw.matchAll(/<<([^]*?)>>\nstream\n/g)]
		.filter((m) => /FlateDecode/.test(m[1]!) && !/Subtype \/Image|Length1/.test(m[1]!))
		.map((m) => {
			const start = m.index + m[0].length;
			const length = Number(/\/Length (\d+)/.exec(m[1]!)![1]);
			return inflateSync(bytes.subarray(start, start + length)).toString('latin1');
		})
		.join('\n');
}

it('draws a double strikethrough as two lines one thickness apart (Word 16)', async () => {
	const { para } = await import('../test-support/styles-numbering-fixture');
	const rects = (content: string) =>
		[...content.matchAll(/([\d.-]+) ([\d.-]+) ([\d.-]+) ([\d.-]+) re\s+f/g)].map((m) => ({
			y: Number(m[2]),
			h: Number(m[4]),
		}));
	const single = rects(await pageContent(para('Struck', '', '<w:strike/>')));
	const double = rects(await pageContent(para('Struck', '', '<w:dstrike/>')));
	expect(single).toHaveLength(1);
	expect(double).toHaveLength(2);
	const [a, b] = double.sort((p, q) => p.y - q.y);
	// One thickness of gap between them, centred on the single line.
	expect(Math.abs(b!.y - a!.y)).toBeCloseTo(2 * Math.abs(a!.h), 3);
	expect((a!.y + b!.y) / 2).toBeCloseTo(single[0]!.y, 3);
});

it('exports outlined and embossed runs with their layers', async () => {
	const { para } = await import('../test-support/styles-numbering-fixture');
	const content = await pageContent(
		para('Hollow', '', '<w:outline/>') + para('Raised', '', '<w:emboss/>'),
	);
	expect(content).toMatch(/ 1 Tr[^]*\(Hollow\) Tj/);
	// The grey copy, the black copy and the text itself.
	expect(content.match(/\(Raised\) Tj/g)).toHaveLength(3);
	expect(content).toMatch(/0\.6 0\.6 0\.6 rg|0\.6 g/);
});
