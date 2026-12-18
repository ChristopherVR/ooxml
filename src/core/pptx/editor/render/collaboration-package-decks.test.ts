import { readFile } from 'node:fs/promises';
import { PptxHandler, type PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';
import { preparePackageSlides } from './collaboration-package';
import { cloneSlides, updateAllSlides, updateElement } from './editor-mutations';

const DECKS = [
	'solution-explorer.pptx',
	'Non_Latin_Arabic_RTL_text_11_Slides_7_3_MB_7f135c4f96.pptx',
];

/** Which pictures a seed shares by path and which it carries inline. */
function sharing(seed: ReturnType<typeof preparePackageSlides>) {
	if (typeof seed === 'string') return seed;
	const pictures = (elements: PptxSlide['elements']): unknown[] =>
		elements.flatMap((el) =>
			el.type === 'group'
				? pictures(el.children)
				: el.type === 'picture' || el.type === 'image'
					? [[el.imagePath, el.imageData?.slice(0, 5)]]
					: [],
		);
	return seed.map((slide) => [slide.backgroundImagePath, pictures(slide.elements)]);
}

describe('package backed collaboration on real decks', () => {
	it.each(DECKS.flatMap((deck) => ['blob', 'lazy'].map((load) => [deck, load] as const)))(
		'%s shares the same pictures by path after edits and undo (%s load)',
		async (deck, load) => {
			const file = await readFile(new URL(`../../__tests__/fixtures/e2e/${deck}`, import.meta.url));
			const handler = new PptxHandler();
			try {
				const { slides } = await handler.load(file.slice().buffer, {
					eagerDecodeImages: load === 'blob',
				});
				const seed = (list: PptxSlide[]) => preparePackageSlides(list, file, 64 << 20);
				const fresh = sharing(seed(slides));
				expect(fresh).not.toBeTypeOf('string');
				// At least one picture is shared by its path alone.
				expect(JSON.stringify(fresh)).toMatch(/\["ppt\/media\/[^"]+",null\]/u);
				const index = slides.findIndex((slide) =>
					slide.elements.some((el) => el.type !== 'picture'),
				);
				const shape = slides[index]!.elements.find((el) => el.type !== 'picture')!;
				for (const edited of [
					updateElement(slides, index, shape.id, { x: shape.x + 5 }),
					updateAllSlides(slides, { transition: { type: 'fade' } as never }),
					cloneSlides(slides),
					structuredClone(slides),
				]) {
					expect(sharing(seed(edited))).toEqual(fresh);
				}
			} finally {
				handler.dispose();
			}
		},
		60_000,
	);
});
