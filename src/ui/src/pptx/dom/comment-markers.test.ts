// @vitest-environment happy-dom
import type { PptxComment } from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';

import { createTranslator } from '../i18n/translator';
import { appendCommentMarkers, updateCommentMarkers } from './comment-markers';

const canvasSize = { width: 960, height: 540 };

describe('appendCommentMarkers', () => {
	it('appends numbered, titled dots inside the stage and routes clicks', () => {
		const stage = document.createElement('div');
		const onClick = vi.fn();
		const comments: PptxComment[] = [
			{ id: 'c1', text: 'Fix the chart', author: 'Alice' },
			{ id: 'c2', text: 'Second note' },
		];
		appendCommentMarkers(document, stage, comments, canvasSize, createTranslator(), onClick);

		const dots = stage.querySelectorAll<HTMLButtonElement>('button.pptxv-comment-marker');
		expect(dots).toHaveLength(2);
		expect(dots[0].title).toBe('Alice: Fix the chart');
		// Missing author falls back to the localized "Unknown".
		expect(dots[1].title).toBe('Unknown: Second note');
		expect(dots[0].textContent).toBe('1');
		expect(dots[1].textContent).toBe('2');
		dots[0].click();
		expect(onClick).toHaveBeenCalledWith('c1');
	});

	it('appends nothing for an empty comment list', () => {
		const stage = document.createElement('div');
		appendCommentMarkers(document, stage, [], canvasSize, createTranslator());
		expect(stage.querySelector('.pptxv-comment-markers')).toBeNull();
	});

	it('describes the marker of an unread comment, and keeps its name', () => {
		const stage = document.createElement('div');
		const comments: PptxComment[] = [
			{ id: '1', text: 'Read', author: 'Alice' },
			{ id: '1', text: 'New', author: 'Bob' },
		];
		appendCommentMarkers(
			document,
			stage,
			comments,
			canvasSize,
			createTranslator(),
			undefined,
			(comment) => comment.author === 'Bob',
		);
		const [read, unread] = stage.querySelectorAll('button');
		expect(read?.hasAttribute('data-pptx-comment-unread')).toBe(false);
		expect(read?.hasAttribute('aria-describedby')).toBe(false);
		expect(unread?.getAttribute('data-pptx-comment-unread')).toBe('true');
		expect(unread?.getAttribute('aria-label')).toBe('Bob: New');
		const label = stage.querySelector(`#${unread?.getAttribute('aria-describedby')}`);
		expect(label?.textContent).toBe('Unread comment');

		// Read in place: the marker stays, and with it the focus.
		updateCommentMarkers(document, stage, comments, canvasSize, createTranslator(), () => false);
		expect(stage.querySelectorAll('button')[1]).toBe(unread);
		expect(unread?.hasAttribute('data-pptx-comment-unread')).toBe(false);
		expect(unread?.hasAttribute('aria-describedby')).toBe(false);
		expect(unread?.textContent).toBe('2');
	});
});
