// oxlint-disable react-hooks/rules-of-hooks
// A collaborator's change arriving while a new slide's layout loads rebuilds
// every slide object and can move the new slide to another index; the layout still lands on it.
import type { PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';
import { ref, shallowRef } from 'vue';

import { useLayoutSlideOperations } from './useLayoutSlideOperations';

const L1 = 'ppt/slideLayouts/slideLayout1.xml';
const L2 = 'ppt/slideLayouts/slideLayout2.xml';
const placeholderIds = ['title', 'subtitle'];

function slide(id: string): PptxSlide {
	return { id, rId: `rId-${id}`, slideNumber: 1, elements: [] } as unknown as PptxSlide;
}

/** What a remote change does: every slide is a new object with the same content. */
const rebuilt = (slides: PptxSlide[]) =>
	slides.map((each) => JSON.parse(JSON.stringify(each)) as PptxSlide);

describe.each([
	['a shallow ref', shallowRef],
	['a deep ref', ref],
] as const)('useLayoutSlideOperations.insertSlideFromLayout with %s', (_name, makeRef) => {
	function mountDeck() {
		let layoutArrives: () => void = () => {};
		const handler = {
			applyLayoutToSlide: vi.fn(async (index: number, layoutPath: string, slides: PptxSlide[]) => {
				const draft = slides[index]!;
				await new Promise<void>((resolve) => {
					layoutArrives = resolve;
				});
				return {
					...draft,
					layoutPath,
					layoutName: 'Title Slide',
					elements: placeholderIds.map((id) => ({ id, type: 'shape' }) as PptxElement),
				};
			}),
			getTemplateElementsForSlide: vi.fn().mockResolvedValue([]),
		};
		const slides = makeRef<PptxSlide[]>([
			{ ...slide('a'), layoutPath: L1 } as PptxSlide,
			slide('b'),
		]);
		const ops = useLayoutSlideOperations({
			slides,
			activeSlideIndex: ref(0),
			handler: shallowRef(handler as unknown as PptxHandler),
			pushHistory: vi.fn(),
		});
		const done = ops.insertSlideFromLayout(L2, 'Title Slide');
		return { slides, handler, done, arrive: () => layoutArrives() };
	}

	const elementIds = (slides: PptxSlide[], id: string) =>
		slides.find((each) => each.id === id)?.elements.map((item) => item.id);

	it('places the placeholders when nothing changed meanwhile', async () => {
		const { slides, handler, done, arrive } = mountDeck();
		await vi.waitFor(() => expect(handler.applyLayoutToSlide).toHaveBeenCalledOnce());
		arrive();
		await done;
		expect(elementIds(slides.value, slides.value[1]!.id)).toStrictEqual(placeholderIds);
	});

	it('places the placeholders when a remote change rebuilt the slide objects meanwhile', async () => {
		const { slides, handler, done, arrive } = mountDeck();
		await vi.waitFor(() => expect(handler.applyLayoutToSlide).toHaveBeenCalledOnce());
		const id = slides.value[1]!.id;
		slides.value = rebuilt(slides.value);
		arrive();
		await done;
		expect(elementIds(slides.value, id)).toStrictEqual(placeholderIds);
	});

	it("places the placeholders on its own slide when a collaborator's slide took its index", async () => {
		const { slides, handler, done, arrive } = mountDeck();
		await vi.waitFor(() => expect(handler.applyLayoutToSlide).toHaveBeenCalledOnce());
		const id = slides.value[1]!.id;
		const next = rebuilt(slides.value);
		next.splice(1, 0, slide('remote-new'));
		slides.value = next;
		arrive();
		await done;
		expect(slides.value.map((each) => each.id)).toStrictEqual(['a', 'remote-new', id, 'b']);
		expect(elementIds(slides.value, id)).toStrictEqual(placeholderIds);
		expect(elementIds(slides.value, 'remote-new')).toStrictEqual([]);
	});

	it('does nothing when the new slide is gone', async () => {
		const { slides, handler, done, arrive } = mountDeck();
		await vi.waitFor(() => expect(handler.applyLayoutToSlide).toHaveBeenCalledOnce());
		const id = slides.value[1]!.id;
		slides.value = rebuilt(slides.value).filter((each) => each.id !== id);
		arrive();
		await done;
		expect(slides.value.map((each) => each.id)).toStrictEqual(['a', 'b']);
	});
});
