import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, it } from 'vitest';

import { PptxHandler, type PptxData } from '../../index';

const fixture = new URL('./fixtures/native-picture-tile-placement.pptx', import.meta.url);

function picture(data: PptxData, name: string) {
	const element = data.slides[0]?.elements.find((item) => item.name === name);
	if (element?.type !== 'picture' && element?.type !== 'image') {
		throw new Error('Expected a native picture-filled shape');
	}
	return element;
}

it('saves the edited tile placement on a native embedded picture fill without changing its neighbor', async () => {
	const file = await readFile(fixture);
	const writer = new PptxHandler();
	const reader = new PptxHandler();
	try {
		const data = await writer.load(new Uint8Array(file).buffer);
		const target = picture(data, 'Native tiled target');
		expect(target).toMatchObject({
			tileOffsetX: 16,
			tileOffsetY: 12,
			tileScaleX: 0.75,
			tileScaleY: 1.2,
			tileAlignment: 'r',
			tileFlip: 'xy',
		});
		target.tileOffsetX = -24;
		target.tileOffsetY = 0;
		target.tileScaleX = 1.4;
		target.tileScaleY = 0.85;
		target.tileAlignment = 'tl';
		const beforeMedia = target.imagePath;
		if (!beforeMedia) throw new Error('Expected a real image package part');
		const saved = await writer.save(data.slides);
		const original = await JSZip.loadAsync(file);
		const updated = await JSZip.loadAsync(saved);
		const emb = original.file(beforeMedia);
		if (!emb) throw new Error('Native image part is missing');
		expect(await updated.file(beforeMedia)?.async('uint8array')).toEqual(
			await emb.async('uint8array'),
		);

		const reloaded = await reader.load(saved);
		expect(picture(reloaded, 'Native tiled target')).toMatchObject({
			imagePath: beforeMedia,
			tileOffsetX: -24,
			tileOffsetY: 0,
			tileScaleX: 1.4,
			tileScaleY: 0.85,
			tileAlignment: 'tl',
			tileFlip: 'xy',
		});
		expect(picture(reloaded, 'Native tiled control')).toMatchObject({
			tileOffsetX: -8,
			tileOffsetY: 12,
			tileScaleX: 1.25,
			tileScaleY: 1.2,
			tileAlignment: 'r',
			tileFlip: 'xy',
		});
	} finally {
		writer.dispose();
		reader.dispose();
	}
});

it('keeps the native tile when an edited scale cannot be represented', async () => {
	const file = await readFile(fixture);
	const writer = new PptxHandler();
	const reader = new PptxHandler();
	try {
		const data = await writer.load(new Uint8Array(file).buffer);
		const target = picture(data, 'Native tiled target');
		target.tileOffsetX = -24;
		target.tileScaleX = 0;

		const saved = await writer.save(data.slides);
		expect(writer.getCompatibilityWarnings().map((warning) => warning.code)).toContain(
			'SAVE_PICTURE_LAYOUT_INVALID',
		);
		expect(picture(await reader.load(saved), 'Native tiled target')).toMatchObject({
			tileScaleX: 0.75,
			tileOffsetX: 16,
			tileAlignment: 'r',
		});
	} finally {
		writer.dispose();
		reader.dispose();
	}
});
