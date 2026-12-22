import { readFile } from 'node:fs/promises';
import { zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { exportPptxFilePdf } from './index';

const fixture = async (name: string) =>
	new Uint8Array(await readFile(new URL(`../__tests__/fixtures/${name}`, import.meta.url)));

describe('exportPptxFilePdf', () => {
	it('prints the slides of a file and leaves its bytes alone', async () => {
		const bytes = await fixture('effect-sound-builtin.pptx');
		const before = bytes.slice();
		const { bytes: pdf } = await exportPptxFilePdf(bytes);
		expect((await openPdf(pdf)).pageCount).toBeGreaterThan(0);
		expect(bytes).toEqual(before);
	});

	it('refuses a file past a load limit', async () => {
		const bytes = await fixture('effect-sound-builtin.pptx');
		for (const limits of [{ maxInputBytes: 10 }, { maxUncompressedBytes: 10 }, { maxEntries: 1 }])
			await expect(exportPptxFilePdf(bytes, { load: { limits } })).rejects.toThrow();
	});

	it('rejects a protected file without its password, and a file that is no presentation', async () => {
		await expect(exportPptxFilePdf(await fixture('encrypted.ppt'))).rejects.toThrow(/protected/);
		await expect(exportPptxFilePdf(Uint8Array.of(1, 2, 3))).rejects.toThrow();
		await expect(exportPptxFilePdf(zipSync({ 'a.txt': Uint8Array.of(1) }))).rejects.toThrow();
	});

	it('hears of each slide when it is read and before it is drawn, and stops when told', async () => {
		const bytes = await fixture('effect-sound-builtin.pptx');
		const heard: string[] = [];
		await exportPptxFilePdf(bytes, {
			load: { onSlideLoaded: ({ slide }) => void heard.push(`read ${slide.slideNumber}`) },
			onSlide: ({ slideNumber }) => void heard.push(`draw ${slideNumber}`),
		});
		expect(heard).toContain('read 1');
		expect(heard).toContain('draw 1');
		const stop = new Error('stop');
		const fail = () => {
			throw stop;
		};
		await expect(exportPptxFilePdf(bytes, { onSlide: fail })).rejects.toBe(stop);
		await expect(exportPptxFilePdf(bytes, { load: { onSlideLoaded: fail } })).rejects.toBe(stop);
	});
});
