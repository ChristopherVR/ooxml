import { readFileSync } from 'node:fs';
import { expect, it, vi } from 'vitest';
import { parseVsdx, type VisioDocumentCache } from './index';
import * as bitmap from './bitmap-picture';

const drawing = () =>
	new Uint8Array(
		readFileSync(new URL('./__fixtures__/bitmap-transparency-native.vsdx', import.meta.url)),
	);

it('shows the bitmaps as stored once the time for converting them is used up', async () => {
	const now = vi.spyOn(Date, 'now');
	let clock = 1_000_000;
	now.mockImplementation(() => (clock += 1100));
	try {
		const { pages, diagnostics } = await parseVsdx(drawing(), {
			limits: { maxRuntimeMs: 1_000_000_000 },
		});
		const types = pages[0]!.shapes.flatMap(({ image }) => (image ? [image.mimeType] : []));
		expect(new Set(types)).toEqual(new Set(['image/png', 'image/bmp']));
		expect(diagnostics.map(({ code }) => code)).toContain('bitmap-not-converted');
	} finally {
		now.mockRestore();
	}
});

it('converts a bitmap once for a drawing that is read again', async () => {
	const convert = vi.spyOn(bitmap, 'visioBitmapToPng');
	try {
		const documentCache: VisioDocumentCache = {};
		const first = await parseVsdx(drawing(), { documentCache });
		const calls = convert.mock.calls.length;
		expect((await parseVsdx(drawing(), { documentCache })).pages).toEqual(first.pages);
		expect(convert).toHaveBeenCalledTimes(calls);
	} finally {
		convert.mockRestore();
	}
});
