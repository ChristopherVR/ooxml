import { mount } from '@vue/test-utils';
import {
	DEFAULT_VIEWER_OPTIONS,
	EMPTY_RESOLVED_CUSTOMIZATION,
	registerPptxWebControls,
	registerSharedSlideRoom,
	writeSlidesToYDoc,
} from 'ooxml-ui/pptx';
import type { ReviewCommentsHost } from 'ooxml-ui/pptx';
import type { PptxComment, PptxElement, PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { defineComponent, h, nextTick, ref } from 'vue';
import * as Y from 'yjs';

import CommentMarkersOverlay from '../components/CommentMarkersOverlay.vue';
import CommentsPanel from '../components/CommentsPanel.vue';
import ReviewSection from '../components/ribbon/ReviewSection.vue';
import SectionList from '../components/SectionList.vue';
import SlidesPaneSidebar from '../components/SlidesPaneSidebar.vue';
import { useCommentReadState } from './useCommentReadState';

/** The first read loads code; on a busy machine that takes a while. */
const LOADED = 10_000;

registerPptxWebControls();
const cleanups: (() => void)[] = [];
afterEach(() => cleanups.splice(0).forEach((cleanup) => cleanup()));

const comment = (id: string, author: string, replies?: PptxComment[]): PptxComment => ({
	id,
	author,
	text: id,
	createdAt: new Date().toISOString(),
	...(replies ? { replies } : {}),
});
const ink = { id: 'i', type: 'ink', x: 0, y: 0, width: 9, height: 9, inkPaths: ['M 0 0 L 9 9'] };

/** The parts that show the read state, under one viewer whose current slide has two threads. */
function mountViewer(enabled = true, canEdit = true, seen = vi.fn(async () => {})) {
	const slides = ref<PptxSlide[]>([
		{
			id: 's1',
			rId: 's1',
			slideNumber: 1,
			elements: [ink as unknown as PptxElement],
			hidden: true,
			comments: [comment('mine', 'Ada', [comment('reply', 'Cara')]), comment('bob', 'Bob')],
		},
	]);
	const markRead = vi.fn(async () => {});
	const canvasSize = { width: 960, height: 540 };
	const host: ReviewCommentsHost = {
		slides: () => slides.value,
		currentSlide: () => 0,
		goToSlide: () => {},
		ensureCommentsOpen: () => {},
		applyComments: () => {},
		deck: {
			slides: () => slides.value,
			commit: (next) => {
				slides.value = [...next];
			},
		},
	};
	const Viewer = defineComponent({
		setup() {
			const root = ref<HTMLElement | null>(null);
			useCommentReadState({
				slides: () => slides.value,
				activeSlideIndex: () => 0,
				viewing: () => false,
				author: () => 'Ada',
				customization: () => ({
					...EMPTY_RESOLVED_CUSTOMIZATION,
					commentReadState: { enabled, provider: { read: async () => [], markRead } },
					slideChanges: { enabled: true, provider: { read: async () => [], markRead: seen } },
				}),
				options: () => DEFAULT_VIEWER_OPTIONS,
				root: () => root.value,
				translate: (key) => key,
			});
			const rail = { canvasSize, mediaDataUrls: new Map(), activeIndex: 0 };
			return () => {
				const comments = slides.value[0]!.comments!;
				return h('div', { ref: root }, [
					h(ReviewSection, {
						canEdit,
						spellCheckEnabled: false,
						onSetSpellCheckEnabled: () => {},
						commentsHost: host,
					}),
					h(CommentsPanel, { comments, authorName: 'Ada' }),
					h(CommentMarkersOverlay, { comments, canvasSize }),
					h(SlidesPaneSidebar, { ...rail, slides: slides.value }),
					h(SectionList, {
						...rail,
						groups: [{ section: null, slides: slides.value, slideIndexes: [0] }] as never,
					}),
				]);
			};
		},
	});
	const wrapper = mount(Viewer, { attachTo: document.body });
	cleanups.push(() => wrapper.unmount());
	const element = wrapper.element as HTMLElement;
	const markAll = () =>
		element.querySelector('[data-ribbon-control="review.compare.markAllRead"]')!;
	return { wrapper, element, slides, markRead, markAll };
}

const text = (id: string) => document.getElementById(id)?.textContent?.trim();

describe('what the user has not read', () => {
	it('marks the pane, the slide and the thumbnails, and clears them at once', async () => {
		const { element, markAll, markRead } = mountViewer(true, false);
		await vi.waitFor(() => expect(markAll().getAttribute('badge')).toBe('2'), LOADED);
		const chips = [...element.querySelectorAll('.pptx-comment-new')];
		expect(
			chips.map((chip) => chip.closest('[data-comment-id]')!.getAttribute('data-comment-id')),
		).toStrictEqual(['reply', 'bob']);
		// The first marker stands for a thread of the user's own with a new reply.
		const markers = [...element.querySelectorAll('[data-pptx-comment-marker]')];
		expect(markers.map((dot) => dot.getAttribute('data-pptx-comment-unread'))).toStrictEqual([
			'true',
			'true',
		]);
		expect(text(markers[0]!.getAttribute('aria-describedby')!)).toBe('Unread comment');
		const rows = [...element.querySelectorAll('[data-pptx-slide-unread="true"]')];
		expect(rows).toHaveLength(2);
		expect(rows[0]!.getAttribute('aria-describedby')!.split(' ').map(text)).toStrictEqual([
			'Hidden',
			'Slide has unread comments',
		]);

		// A read-only deck too.
		markAll().shadowRoot!.querySelector('button')!.click();
		await nextTick();
		expect(
			element.querySelector('[data-pptx-comment-unread], [data-pptx-slide-unread]'),
		).toBeNull();
		expect(markAll().hasAttribute('disabled')).toBeTruthy();
		expect(markRead).toHaveBeenCalledOnce();
	});

	it('shows nothing when the host has it off', async () => {
		const { element, markAll } = mountViewer(false);
		await nextTick();
		expect(
			element.querySelector('[data-pptx-comment-unread], [data-pptx-slide-unread]'),
		).toBeNull();
		expect(markAll().getAttribute('title')).toBe('Unread comments are not marked here');
	});

	it('deletes the ink of the deck from the menu of Hide Ink', () => {
		const { element, slides } = mountViewer();
		element.querySelector('pptx-ui-ribbon-section')!.runMenuRow('review.ink.deleteAll');
		expect(slides.value[0]!.elements).toStrictEqual([]);
	});
});

describe('slides that others changed', () => {
	it('marks both thumbnail lists until Mark All as Read', async () => {
		const seen = vi.fn(async () => {});
		const { element, slides, markAll } = mountViewer(true, false, seen);
		const doc = new Y.Doc();
		writeSlidesToYDoc(slides.value, doc as never, {
			createMap: () => new Y.Map() as never,
			createArray: () => new Y.Array() as never,
			createText: () => new Y.Text() as never,
		});
		cleanups.push(registerSharedSlideRoom(doc, { roomId: 'room', userName: 'Ada' }));
		await vi.waitFor(() => expect(seen).toHaveBeenCalled(), LOADED);
		// Somebody else changes the first slide.
		const other = new Y.Doc();
		Y.applyUpdate(other, Y.encodeStateAsUpdate(doc));
		(other.getArray('pptx:slides').get(0) as Y.Map<unknown>).set('backgroundColor', '#000000');
		Y.applyUpdate(doc, Y.encodeStateAsUpdate(other), 'remote');
		await vi.waitFor(
			() => expect(element.querySelectorAll('[data-pptx-slide-unread="changes"]')).toHaveLength(2),
			LOADED,
		);
		const row = element.querySelector('[data-pptx-slide-unread="changes"]')!;
		expect(row.getAttribute('aria-describedby')!.split(' ').map(text)).toContain(
			'Slide has unread changes and comments',
		);
		markAll().shadowRoot!.querySelector('button')!.click();
		await nextTick();
		expect(element.querySelector('[data-pptx-slide-unread]')).toBeNull();
	});
});
