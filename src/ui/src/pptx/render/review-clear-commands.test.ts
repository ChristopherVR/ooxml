import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';

import { COMMENT_READ_OFF } from './controller/comment-read-controller';
import { reviewClearState, runReviewClearCommand } from './review-clear-commands';

const ink = { id: 'i', type: 'ink', x: 0, y: 0, width: 9, height: 9, inkPaths: ['M 0 0 L 9 9'] };
const slide = (elements: unknown[]) =>
	({ id: 's', elements: elements as PptxElement[] }) as PptxSlide;

function parts() {
	const slides = [slide([ink]), slide([])];
	const commit = vi.fn();
	const read = {
		getSnapshot: () => ({ ...COMMENT_READ_OFF, ribbon: { unread: 2, showBadge: true } }),
		markAllRead: vi.fn(),
	};
	return { read, commit, host: { currentSlide: () => 1, deck: { slides: () => slides, commit } } };
}

describe('the clearing commands of Review', () => {
	it('describes the unread comments and the ink, without the rows the host hid', () => {
		const { read, host } = parts();
		const hidden = new Set(['review.ink.deleteAll'] as const);
		expect(reviewClearState({ read, host }, { hiddenRibbonControls: hidden })).toEqual({
			commentReadState: { unread: 2, showBadge: true },
			ink: { onSlide: false, inDeck: true, hidden },
		});
		const off = { getSnapshot: () => COMMENT_READ_OFF, markAllRead: vi.fn() };
		const none = { hiddenRibbonControls: new Set<never>() };
		expect(reviewClearState({ read: off, host: undefined }, none)).toEqual({});
	});

	it('marks as read in a read-only deck too, and deletes ink only in an editable one', () => {
		const { read, host, commit } = parts();
		const run = (id: string, editable: boolean) =>
			runReviewClearCommand(id, { read, host, editable });
		expect(run('review.compare.markAllRead', false)).toBe(true);
		expect(read.markAllRead).toHaveBeenCalledOnce();
		expect(run('review.ink.deleteAll', false)).toBe(true);
		expect(commit).not.toHaveBeenCalled();
		expect(run('review.ink.deleteAll', true)).toBe(true);
		expect(commit).toHaveBeenCalledOnce();
		expect(run('review.compare.compare', true)).toBe(false);
	});
});
