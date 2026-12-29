// @vitest-environment happy-dom
import { DEFAULT_VIEWER_OPTIONS, EMPTY_RESOLVED_CUSTOMIZATION } from 'ooxml-ui/pptx';
import type { CommentReadController } from 'ooxml-ui/pptx';
import type { PptxComment, PptxSlide } from 'pptx-viewer-core';
import React, { act, StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { useCommentReadState } from '../hooks/useCommentReadState';
import { CommentReadContext, useUnreadSlideCue } from './comment-read-context';
import { fixedCommentRead } from './comment-read.test-support';
import { InspectorCommentRow } from './inspector/InspectorCommentRow';
import { SlideItem } from './slides-pane/SlideItem';

/** The first read loads code; on a busy machine that takes a while. */
const LOADED = 10_000;

vi.mock(import('../i18n/use-translation'), () => ({
	useTranslation: () => ({ t: (key: string) => key }),
}));

const cleanups: (() => void)[] = [];
afterEach(() => cleanups.splice(0).forEach((cleanup) => cleanup()));

function render(node: React.ReactNode, read: CommentReadController | null = null) {
	const el = document.createElement('div');
	document.body.append(el);
	const root = createRoot(el);
	const draw = (next: React.ReactNode) =>
		act(() =>
			root.render(<CommentReadContext.Provider value={read}>{next}</CommentReadContext.Provider>),
		);
	draw(node);
	cleanups.push(() => {
		act(() => root.unmount());
		el.remove();
	});
	return { el, draw };
}

const noop = () => {};
const comment = (id: string, replies?: PptxComment[]): PptxComment => ({
	id,
	author: 'Bob',
	text: id,
	createdAt: new Date().toISOString(),
	...(replies ? { replies } : {}),
});

describe('what the user has not read', () => {
	it('puts a chip on a new reply and not on the comment that was read before', () => {
		const { el } = render(
			<InspectorCommentRow
				comment={comment('old', [comment('reply')])}
				canEdit={false}
				activeSlide={undefined}
				editingCommentId={null}
				commentEditDraft=''
				replyingToCommentId={null}
				replyDraftByCommentId={{}}
				onStartEditComment={noop}
				onSaveEditComment={noop}
				onCancelEditComment={noop}
				onSetCommentEditDraft={noop}
				onDeleteComment={noop}
				onSelectElement={noop}
			/>,
			fixedCommentRead({ isNew: ({ id }) => id === 'reply' }),
		);
		const chips = [...el.querySelectorAll('.pptx-comment-new')];
		expect(
			chips.map((chip) => chip.closest('[data-comment-id]')!.getAttribute('data-comment-id')),
		).toStrictEqual(['reply']);
		expect(
			el.querySelector('[data-comment-id="old"]')!.hasAttribute('data-pptx-comment-unread'),
		).toBeFalsy();
	});

	it('marks the thumbnail of a slide others changed, with its own words', () => {
		const slide = { id: 's', rId: 's', slideNumber: 1, elements: [] } as PptxSlide;
		const { el } = render(
			<SlideItem
				slide={slide}
				templateElements={[]}
				slideIndex={0}
				isActive={false}
				canvasSize={{ width: 960, height: 540 }}
				canEdit
				onSelectSlide={noop}
				onSlideContextMenu={noop}
				onOpenSlideCtxMenu={noop}
				onDragStart={noop}
				onDragOver={noop}
				onDrop={noop}
				slideRef={noop}
			/>,
			fixedCommentRead({
				unreadBySlide: [],
				slideChanges: { count: 1, changed: [true], entries: [] },
			}),
		);
		const row = el.querySelector('[data-pptx-slide-unread="changes"]')!;
		const id = row.getAttribute('aria-describedby')!;
		expect(document.getElementById(id)?.textContent).toBe('pptx.slideChanges.slideUnread');
	});

	it('describes the thumbnail of a slide with unread comments', () => {
		const slide = { id: 's', rId: 's', slideNumber: 1, elements: [], hidden: true } as PptxSlide;
		const { el } = render(
			<SlideItem
				slide={slide}
				templateElements={[]}
				slideIndex={1}
				isActive={false}
				canvasSize={{ width: 960, height: 540 }}
				canEdit
				onSelectSlide={noop}
				onSlideContextMenu={noop}
				onOpenSlideCtxMenu={noop}
				onDragStart={noop}
				onDragOver={noop}
				onDrop={noop}
				slideRef={noop}
			/>,
			fixedCommentRead({ unreadBySlide: [0, 2] }),
		);
		const row = el.querySelector('[data-pptx-slide-unread="true"]')!;
		const described = row
			.getAttribute('aria-describedby')!
			.split(' ')
			.map((id) => document.getElementById(id)?.textContent);
		expect(described).toHaveLength(2);
		expect(described[1]).toBe('pptx.comments.slideUnread');
	});

	it('keeps working in Strict Mode, which mounts twice', async () => {
		const slides = [{ id: 's', comments: [comment('c')] }] as PptxSlide[];
		const provider = { read: async () => [], markRead: async () => {} };
		const Count = () => <b>{Number(useUnreadSlideCue(0).unread)}</b>;
		function Viewer() {
			const read = useCommentReadState({
				state: {
					slides,
					activeSlideIndex: 0,
					mode: 'edit',
					showSlideSorter: true,
					showReadingView: false,
					containerRef: { current: document.body },
				},
				author: 'Ada',
				customization: {
					...EMPTY_RESOLVED_CUSTOMIZATION,
					commentReadState: { enabled: true, provider },
				},
				options: DEFAULT_VIEWER_OPTIONS,
			});
			return (
				<CommentReadContext.Provider value={read}>
					<Count />
				</CommentReadContext.Provider>
			);
		}
		const { el } = render(
			<StrictMode>
				<Viewer />
			</StrictMode>,
		);
		await vi.waitFor(() => expect(el.textContent).toBe('1'), LOADED);
	});
});
