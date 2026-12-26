import { registerPptxWebControls } from 'ooxml-ui/pptx';
import type { ReviewCommentsHost } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
// @vitest-environment happy-dom
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { CommentReadContext } from '../comment-read-context';
import { fixedCommentRead } from '../comment-read.test-support';
import { ReviewSection } from './ReviewSection';
import type { ReviewSectionProps } from './ReviewSection';

vi.mock(import('../../i18n/use-translation'), () => ({
	useTranslation: () => ({ t: (key: string) => key }),
}));
registerPptxWebControls();
const cleanups: (() => void)[] = [];
afterEach(() => {
	cleanups.splice(0).forEach((cleanup) => cleanup());
});

function mount(
	props: Partial<ReviewSectionProps> = {},
	read: React.ContextType<typeof CommentReadContext> = null,
) {
	const el = document.createElement('div');
	document.body.append(el);
	const root = createRoot(el);
	const initial: ReviewSectionProps = {
		canEdit: true,
		spellCheckEnabled: false,
		onSetSpellCheckEnabled: vi.fn(),
		...props,
	};
	const update = (next: Partial<ReviewSectionProps>) =>
		act(() =>
			root.render(
				<CommentReadContext.Provider value={read}>
					<ReviewSection {...initial} {...next} />
				</CommentReadContext.Provider>,
			),
		);
	update({});
	cleanups.push(() => {
		act(() => root.unmount());
		el.remove();
	});
	const host = (id: string) =>
		el.querySelector<HTMLElement>(`[data-ribbon-control="review.${id}"]`)!;
	const button = (id: string) => host(id).shadowRoot!.querySelector<HTMLButtonElement>('button')!;
	return { el, update, host, button };
}

describe('review shared commands', () => {
	it('routes every supported command to its native callback', () => {
		const spelling = vi.fn(),
			comments = vi.fn(),
			compare = vi.fn(),
			accessibility = vi.fn(),
			language = vi.fn();
		const view = mount({
			onSetSpellCheckEnabled: spelling,
			onToggleComments: comments,
			onCompare: compare,
			onOpenAccessibilityCheck: accessibility,
			onSetLanguage: language,
		});
		act(() => {
			for (const id of [
				'proofing.spelling',
				'accessibility.check',
				'language.language',
				'compare.compare',
				'comments.newComment',
				'comments.showComments',
			]) {
				view.button(id).click();
			}
		});
		expect(spelling).toHaveBeenCalledExactlyOnceWith(true);
		expect(accessibility).toHaveBeenCalledOnce();
		expect(language).toHaveBeenCalledOnce();
		expect(compare).toHaveBeenCalledOnce();
		expect(comments).toHaveBeenCalledTimes(2);
		expect(comments).toHaveBeenNthCalledWith(1, true);
		expect(view.el.querySelectorAll('pptx-ui-ribbon-group')).toHaveLength(7);
		expect(
			view.host('ink.hideInk').closest('[data-ribbon-group]')?.getAttribute('data-ribbon-group'),
		).toBe('review.ink');
	});

	it('keeps focused buttons, controlled state and independent instances through updates', () => {
		const callback = vi.fn();
		const first = mount({ onToggleComments: callback, onCompare: callback });
		const second = mount();
		first.button('proofing.spelling').focus();
		first.update({
			spellCheckEnabled: true,
			isCommentsPanelOpen: true,
			slideCommentCount: 5,
			canEdit: false,
		});
		expect(first.host('proofing.spelling')).toBe(document.activeElement);
		expect(first.button('proofing.spelling').getAttribute('aria-pressed')).toBe('true');
		expect(second.button('proofing.spelling').getAttribute('aria-pressed')).toBe('false');
		expect(first.host('comments.newComment').getAttribute('badge')).toBe('5');
		expect(first.button('comments.showComments').getAttribute('aria-pressed')).toBe('true');
		act(() => first.button('compare.compare').click());
		expect(callback).not.toHaveBeenCalled();
		for (const id of [
			'proofing.thesaurus',
			'language.translate',
			'compare.markAllRead',
			'comments.delete',
			'comments.previous',
			'comments.next',
			'protect.readOnly',
			'protect.restrictPermission',
		]) {
			expect(first.button(id).disabled).toBeTruthy();
		}
		first.update({ slideCommentCount: 0 });
		expect(first.host('comments.newComment').hasAttribute('badge')).toBeFalsy();
	});

	it('drives Previous, Next and Delete through the comments host', () => {
		const slides = [{ comments: [{ id: 'a', text: 'a' }] }, { comments: [{ id: 'b', text: 'b' }] }];
		const log: string[] = [];
		const commentsHost: ReviewCommentsHost = {
			slides: () => slides,
			currentSlide: () => 0,
			goToSlide: (index) => log.push(`go:${index}`),
			ensureCommentsOpen: () => log.push('open'),
			applyComments: (changes) => log.push(`apply:${changes.length}`),
		};
		const view = mount({ commentsHost });
		expect(view.button('comments.next').disabled).toBeFalsy();
		// Nothing is current yet.
		expect(view.button('comments.delete').disabled).toBeTruthy();
		act(() => view.button('comments.next').click());
		act(() => view.button('comments.next').click());
		expect(log).toStrictEqual(['open', 'open', 'go:1']);
		expect(view.button('comments.delete').disabled).toBeFalsy();
		act(() => view.button('comments.delete').click());
		expect(log.at(-1)).toBe('apply:1');
	});

	it('marks every comment as read in a read-only deck too, and says why it cannot', () => {
		const read = fixedCommentRead({ ribbon: { unread: 3, showBadge: true } });
		const view = mount({ canEdit: false }, read);
		expect(view.host('compare.markAllRead').getAttribute('badge')).toBe('3');
		act(() => view.button('compare.markAllRead').click());
		expect(read.markAllRead).toHaveBeenCalledOnce();
		const off = mount();
		expect(off.button('compare.markAllRead').disabled).toBeTruthy();
		expect(off.host('compare.markAllRead').getAttribute('title')).toBe(
			'Unread comments are not marked here',
		);
	});

	it('deletes the ink of the deck from the menu of Hide Ink', () => {
		const ink = {
			id: 'i',
			type: 'ink',
			x: 0,
			y: 0,
			width: 9,
			height: 9,
			inkPaths: ['M 0 0 L 9 9'],
		};
		const slides = [{ id: 's', elements: [ink] }] as unknown as PptxSlide[];
		const commit = vi.fn<(next: readonly PptxSlide[]) => void>();
		const commentsHost: ReviewCommentsHost = {
			slides: () => slides,
			currentSlide: () => 0,
			goToSlide: vi.fn(),
			ensureCommentsOpen: vi.fn(),
			applyComments: vi.fn(),
			deck: { slides: () => slides, commit },
		};
		const view = mount({ commentsHost });
		const section = view.el.querySelector('pptx-ui-ribbon-section')!;
		act(() => section.runMenuRow('review.ink.deleteAll'));
		expect(commit.mock.calls[0]![0][0]!.elements).toStrictEqual([]);
	});
});
