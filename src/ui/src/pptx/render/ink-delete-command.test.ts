// @vitest-environment node
import { PptxHandler, PresentationBuilder } from 'ooxml-core/pptx';
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';

import { inkToDelete, isInkDeleteCommand, runInkDeleteCommand } from './ink-delete-command';

const ink = (id: string): PptxElement =>
	({
		id,
		type: 'ink',
		x: 20,
		y: 20,
		width: 100,
		height: 60,
		inkPaths: ['M 0 0 L 50 30 L 100 60'],
		inkColors: ['#ff0000'],
		inkWidths: [3],
		inkOpacities: [1],
	}) as PptxElement;

async function deck() {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	for (const name of ['One', 'Two', 'Three']) {
		const slide = createSlide('Blank')
			.addText(name, { x: 10, y: 10, width: 200, height: 40 })
			.build();
		if (name !== 'Three') slide.elements.push(ink(`ink-${name}`));
		data.slides.push(slide);
	}
	return { handler, slides: data.slides };
}

function host(slides: PptxSlide[], current: number) {
	const commit = vi.fn<(next: readonly PptxSlide[]) => void>();
	return { commit, currentSlide: () => current, deck: { slides: () => slides, commit } };
}

const types = (slides: readonly PptxSlide[]) =>
	slides.map(({ elements }) => elements.map(({ type }) => type));

describe('Delete All Ink', () => {
	it('knows where there is ink', async () => {
		const { slides } = await deck();
		expect(inkToDelete(slides, 0)).toEqual({ onSlide: true, inDeck: true });
		expect(inkToDelete(slides, 2)).toEqual({ onSlide: false, inDeck: true });
		expect(inkToDelete(slides.slice(2), 0)).toEqual({ onSlide: false, inDeck: false });
		expect(inkToDelete([], 0)).toEqual({ onSlide: false, inDeck: false });
		expect(isInkDeleteCommand('review.ink.deleteAll')).toBe(true);
		expect(isInkDeleteCommand('review.ink.hideInk')).toBe(false);
	});

	it('clears this slide, or every slide in one step, and keeps the slides without ink', async () => {
		const { slides } = await deck();
		const one = host(slides, 0);
		expect(runInkDeleteCommand('review.ink.deleteSlide', one)).toBe(true);
		const [after] = one.commit.mock.calls[0]!;
		expect(types(after)).toEqual([['text'], ['text', 'ink'], ['text']]);
		expect(after[1]).toBe(slides[1]);

		const all = host(slides, 2);
		expect(runInkDeleteCommand('review.ink.deleteAll', all)).toBe(true);
		expect(all.commit).toHaveBeenCalledOnce();
		expect(types(all.commit.mock.calls[0]![0])).toEqual([['text'], ['text'], ['text']]);
		expect(all.commit.mock.calls[0]![0][2]).toBe(slides[2]);
		// The deck itself is only changed through the commit, so one Undo restores it.
		expect(types(slides)).toEqual([['text', 'ink'], ['text', 'ink'], ['text']]);
	});

	it('commits nothing when the slide has no ink', async () => {
		const { slides } = await deck();
		const target = host(slides, 2);
		expect(runInkDeleteCommand('review.ink.deleteSlide', target)).toBe(false);
		expect(target.commit).not.toHaveBeenCalled();
		expect(runInkDeleteCommand('review.ink.deleteAll', { currentSlide: () => 0 })).toBe(false);
	});

	it('is gone from the saved file, including ink the file was opened with', async () => {
		const { handler, slides } = await deck();
		const reader = new PptxHandler();
		const buffer = (bytes: Uint8Array) => new Uint8Array(bytes).buffer;
		const opened = await reader.load(buffer(await handler.save(slides)));
		expect(inkToDelete(opened.slides, 0)).toEqual({ onSlide: true, inDeck: true });
		const target = host(opened.slides, 0);
		runInkDeleteCommand('review.ink.deleteAll', target);
		const saved = await reader.save([...target.commit.mock.calls[0]![0]]);
		const again = await new PptxHandler().load(buffer(saved));
		expect(inkToDelete(again.slides, 0)).toEqual({ onSlide: false, inDeck: false });
		expect(again.slides.map(({ elements }) => elements.length)).toEqual([1, 1, 1]);
	});
});
