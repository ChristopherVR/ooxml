import type { PptxComment } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { buildCommentMarkers } from './comment-markers';
import { unreadCommentCue, unreadSlideCue } from './comment-read-cues';
import { EDITOR_CHROME_CSS } from './editor-chrome';

describe('unread cues', () => {
	it('mark only what is unread, and point at a text node', () => {
		expect(unreadCommentCue(false, 'pane', 0)).toEqual({
			unread: false,
			marker: undefined,
			labelId: undefined,
		});
		expect(unreadCommentCue(true, 'pane', '1-2')).toEqual({
			unread: true,
			marker: 'true',
			labelId: 'pptx-comment-unread-pane-1-2',
		});
		expect(unreadSlideCue({ unreadBySlide: [] }, 'rail', 3).unread).toBe(false);
		const comments = unreadSlideCue({ unreadBySlide: [0, 0, 0, 2] }, 'rail', 3);
		expect(comments).toMatchObject({
			labelId: 'pptx-slide-unread-rail-3',
			marker: 'true',
			labelKey: 'pptx.comments.slideUnread',
		});
	});

	it('mark a slide others changed, with or without unread comments', () => {
		const changed = { changed: [true, true] };
		expect(unreadSlideCue({ unreadBySlide: [], slideChanges: changed }, 'rail', 0)).toMatchObject({
			unread: true,
			marker: 'changes',
			labelKey: 'pptx.slideChanges.slideUnread',
		});
		expect(
			unreadSlideCue({ unreadBySlide: [0, 1], slideChanges: changed }, 'rail', 1).labelKey,
		).toBe('pptx.slideChanges.slideUnreadAndComments');
	});

	it('tell apart two comments with the same id, as two authors can have in a file', () => {
		const comments = [
			{ id: '1', author: 'Ada', text: 'a' },
			{ id: '1', author: 'Bob', text: 'b' },
		] as PptxComment[];
		const markers = buildCommentMarkers(comments, 960, 540, '?', ({ author }) => author === 'Bob');
		expect(markers.map(({ unread }) => unread.labelId)).toEqual([
			undefined,
			'pptx-comment-unread-marker-1',
		]);
		expect(buildCommentMarkers(comments, 960, 540, '?').some(({ unread }) => unread.unread)).toBe(
			false,
		);
	});

	it('have their look in the editor chrome, with system colours in high contrast', () => {
		expect(EDITOR_CHROME_CSS).toContain('[data-pptx-slide-unread]::after');
		expect(EDITOR_CHROME_CSS).toMatch(/forced-colors: active[^]*Highlight/u);
	});
});
