// Seeds a room from a deck every participant has, through every pairing of the entries a
// consumer may combine (ESM and CJS, `ooxml-core/pptx` to load and
// `ooxml-core/pptx/editor/render/collaboration-sync` to seed). Each entry is a bundle of its own,
// so this fails when what a load records about its pictures is kept where the seed cannot read it.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';

const pixel =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz0AAAAASUVORK5CYII=';
const { PresentationBuilder } = await import('ooxml-core/pptx');
const { handler: builder, createSlide } = await PresentationBuilder.create();
const built = [0, 1].map(() =>
	createSlide('Blank').addImage(pixel, { x: 10, y: 10, width: 100, height: 100 }).build(),
);
built[0] = { ...built[0], backgroundImage: pixel };
const file = new Uint8Array(await builder.save(built));
builder.dispose();

const require = createRequire(import.meta.url);
const loaders = [(specifier) => import(specifier), async (specifier) => require(specifier)];
let checked = 0;
for (const loadPptx of loaders) {
	for (const loadSync of loaders) {
		const { PptxHandler } = await loadPptx('ooxml-core/pptx');
		const sync = await loadSync('ooxml-core/pptx/editor/render/collaboration-sync');
		for (const options of [
			{},
			{ eagerDecodeImages: true },
			{ eagerDecodeImages: true, preferDataUrls: true },
		]) {
			const handler = new PptxHandler();
			try {
				const { slides } = await handler.load(file.slice().buffer, options);
				assert.ok(slides[0].backgroundImagePath, 'the background has a package path');
				// A copy, such as an undo snapshot or a worker message, is trusted as the original is.
				for (const list of [slides, structuredClone(slides)]) {
					const seed = sync.preparePackageSlides(list, file, 0);
					assert.ok(Array.isArray(seed), `the seed declined with ${seed}`);
					const pictures = seed.flatMap((slide) => slide.elements);
					assert.equal(pictures.length, 2);
					assert.ok(pictures.every((picture) => picture.imagePath && !picture.imageData));
					assert.equal(seed[0].backgroundImagePath, slides[0].backgroundImagePath);
					assert.ok(!JSON.stringify(seed).includes('base64'), 'no picture is inlined');
				}
				checked++;
			} finally {
				handler.dispose();
			}
		}
	}
}
assert.equal(checked, 12);
