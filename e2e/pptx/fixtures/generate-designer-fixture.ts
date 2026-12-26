/**
 * Generates `designer.pptx`, the slides that `designer.spec.ts` asks design ideas for:
 *
 *   1. a title with a subtitle;
 *   2. a title with a list;
 *   3. a title with a picture of 640 by 400 pixels;
 *   4. a title with a shape the author drew, which gets no ideas.
 *
 * Re-runnable: `bun run e2e/fixtures/generate-designer-fixture.ts`; `global-setup.ts` runs it too.
 */
import { resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { crc32, deflateSync } from 'node:zlib';

import { PptxHandler } from 'pptx-viewer-core';

import { writeFixtureDeterministic } from './write-fixture';

/** A hill under a sky, so that a cropped picture looks different from a whole one. */
function landscape(width: number, height: number): string {
	const row = width * 3 + 1;
	const pixels = Buffer.alloc(row * height);
	for (let y = 0; y < height; y += 1) {
		for (let x = 0; x < width; x += 1) {
			const isHill = y > height * (0.65 - 0.25 * Math.sin((x / width) * Math.PI));
			const color = isHill ? [40, 110 + (y % 40), 70] : [120 + y / 4, 170 + y / 6, 235];
			pixels.set(color.map(Math.round), y * row + 1 + x * 3);
		}
	}
	const chunk = (type: string, data: Buffer): Buffer => {
		const body = Buffer.concat([Buffer.from(type, 'latin1'), data]);
		const size = Buffer.alloc(4);
		size.writeUInt32BE(data.length);
		const check = Buffer.alloc(4);
		check.writeUInt32BE(crc32(body));
		return Buffer.concat([size, body, check]);
	};
	const header = Buffer.alloc(13);
	header.writeUInt32BE(width, 0);
	header.writeUInt32BE(height, 4);
	header.set([8, 2, 0, 0, 0], 8);
	const png = Buffer.concat([
		Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
		chunk('IHDR', header),
		// Stored, not compressed: the bytes then do not depend on the zlib version.
		chunk('IDAT', deflateSync(pixels, { level: 0 })),
		chunk('IEND', Buffer.alloc(0)),
	]);
	return `data:image/png;base64,${png.toString('base64')}`;
}

export async function generateDesignerFixture(): Promise<void> {
	const { handler, data, createSlide } = await PptxHandler.createBlank({
		title: 'Designer Fixture',
		initialSlideCount: 0,
	});
	data.slides.push(
		createSlide('Title Slide')
			.addPlaceholder('ctrTitle', 'Coast walks')
			.addPlaceholder('subTitle', 'A plan for the summer')
			.build(),
		createSlide('Title and Content')
			.addPlaceholder('title', 'What to bring')
			.addPlaceholder('body', 'Water and lunch\nA map of the coast\nShoes for wet rocks')
			.build(),
		createSlide('Title Only')
			.addPlaceholder('title', 'The view from the hill')
			.addImage(landscape(640, 400), { x: 320, y: 220, width: 640, height: 400 })
			.build(),
		createSlide('Title Only')
			.addPlaceholder('title', 'The way there')
			.addShape('rightArrow', { x: 400, y: 320, width: 400, height: 160 })
			.build(),
	);
	const path = resolve(fileURLToPath(new URL('.', import.meta.url)), 'designer.pptx');
	await writeFixtureDeterministic(path, await handler.save(data.slides));
}

if (process.argv[1]?.endsWith('generate-designer-fixture.ts')) await generateDesignerFixture();
