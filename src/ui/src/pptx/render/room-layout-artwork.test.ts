import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';

import { createRoomLayoutArtwork } from './room-layout-artwork';
import type { TemplateElementMap } from './template-editing';

const L1 = 'ppt/slideLayouts/slideLayout1.xml';
const L2 = 'ppt/slideLayouts/slideLayout2.xml';

const slide = (id: string, layoutPath?: string, elements: unknown[] = []): PptxSlide =>
	({ id, elements, ...(layoutPath ? { layoutPath } : {}) }) as unknown as PptxSlide;
const art = (layoutPath: string): PptxElement[] =>
	[{ id: `layout-${layoutPath}`, type: 'shape' }] as unknown as PptxElement[];

function deck(slides: PptxSlide[], kept: TemplateElementMap = {}) {
	const recorded = new Map(slides.map((item) => [item.id, item.layoutPath]));
	const state = { slides, kept, writes: 0 };
	const handler = {
		slideLayoutPath: (id: string) => recorded.get(id),
		followSlideLayout: vi.fn(async (id: string, path: string) => {
			recorded.set(id, path);
			return art(path);
		}),
	};
	let open: typeof handler | null = handler;
	const artwork = createRoomLayoutArtwork({
		getHandler: () => open,
		getSlides: () => state.slides,
		getTemplateElements: () => state.kept,
		updateTemplateElements: (update) => {
			state.kept = update(state.kept);
			state.writes += 1;
		},
	});
	const adopt = (next: PptxSlide[]): void => {
		artwork.roomChanging(state.slides);
		state.slides = next;
		artwork.roomChanged();
	};
	return {
		state,
		handler,
		adopt,
		close: () => {
			open = null;
		},
	};
}

const settled = () => new Promise((resolve) => setTimeout(resolve, 0));

describe('the layout artwork of slides a room changes', () => {
	it('reads it for a slide somebody added and one that got another layout', async () => {
		const { state, handler, adopt } = deck([slide('a', L1), slide('b', L1)], {
			a: art(L1),
			b: art(L1),
		});
		adopt([slide('a', L1), slide('b', L2), slide('new', L2)]);
		await settled();
		expect(handler.followSlideLayout.mock.calls).toStrictEqual([
			['b', L2],
			['new', L2],
		]);
		expect(state.kept).toStrictEqual({ a: art(L1), b: art(L2), new: art(L2) });
		expect(state.writes).toBe(1);
	});

	it('reads nothing when no layout changed, also for a slide without artwork', async () => {
		const { state, handler, adopt } = deck([slide('a', L1), slide('blank')], {});
		adopt([slide('a', L1), slide('blank')]);
		await settled();
		expect(handler.followSlideLayout).not.toHaveBeenCalled();
		expect(state.writes).toBe(0);
	});

	it('reads it when a layout of the room has come, and as before when nobody described it', async () => {
		const { state, handler, adopt } = deck([slide('a', L1)], { a: art(L1) });
		const lacking = `room-layout:x1:${L2}`;
		const untold = `room-layout:x1~:${L1}`;
		adopt([slide('a', untold), slide('new', lacking)]);
		await settled();
		expect(handler.followSlideLayout.mock.calls).toStrictEqual([['new', lacking]]);
		adopt([slide('a', untold), slide('new', L2)]);
		await settled();
		expect(handler.followSlideLayout.mock.calls.slice(1)).toStrictEqual([['new', L2]]);
		expect(state.kept).toStrictEqual({ a: art(L1), new: art(L2) });
	});

	it('leaves a slide alone that brings its inherited shapes, and one without a layout', async () => {
		const { handler, adopt } = deck([]);
		adopt([slide('own', L1, [{ id: 'layout-shape-1', type: 'shape' }]), slide('plain')]);
		await settled();
		expect(handler.followSlideLayout).not.toHaveBeenCalled();
	});

	it('shows the last of two layouts that follow each other', async () => {
		const { state, adopt } = deck([slide('a', L1)], { a: art(L1) });
		adopt([slide('a', L2)]);
		adopt([slide('a', L1)]);
		await settled();
		expect(state.kept).toStrictEqual({ a: art(L1) });
	});

	it('keeps a layout this person chose while another one was being read', async () => {
		const { state, adopt } = deck([slide('a', L1)], { a: art(L1) });
		adopt([slide('a', L2)]);
		state.slides = [slide('a', L1)];
		await settled();
		expect(state.kept).toStrictEqual({ a: art(L1) });
	});

	it('drops what it read when the presentation is gone', async () => {
		const { state, adopt, close } = deck([slide('a', L1)], { a: art(L1) });
		adopt([slide('a', L2)]);
		close();
		await settled();
		expect(state.kept).toStrictEqual({ a: art(L1) });
	});

	it('survives a layout that cannot be read', async () => {
		const { state, handler, adopt } = deck([]);
		handler.followSlideLayout.mockRejectedValueOnce(new Error('broken'));
		adopt([slide('a', L1), slide('b', L1)]);
		await settled();
		expect(state.kept).toStrictEqual({ b: art(L1) });
	});
});
