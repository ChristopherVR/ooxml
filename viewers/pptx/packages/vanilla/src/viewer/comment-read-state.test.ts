import {
	type PptxUiRibbonSectionElement,
	registerSharedSlideRoom,
	writeSlidesToYDoc,
} from 'ooxml-ui/pptx';
import type { PptxComment, PptxElement } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { BuildingBlocksViewer } from '../building-blocks/blocks-viewer';
import { PptxViewer } from './PptxViewer';

/** The first read loads code; on a busy machine that takes a while. */
const LOADED = 10_000;

let viewer: PptxViewer | undefined;
afterEach(() => {
	viewer?.destroy();
	viewer = undefined;
	document.body.replaceChildren();
});

const comment = (id: string, author: string, replies?: PptxComment[]): PptxComment => ({
	id,
	author,
	text: id,
	createdAt: new Date().toISOString(),
	...(replies ? { replies } : {}),
});
const ink = { id: 'i', type: 'ink', x: 0, y: 0, width: 9, height: 9, inkPaths: ['M 0 0 L 9 9'] };
const base = { rId: 'r', slideNumber: 1, elements: [] };

/** A viewer on slide 2, with two threads on slide 1. */
function mount(
	enabled = true,
	editable = true,
	authorName: string | undefined = 'Ada',
	seen = vi.fn(async () => {}),
) {
	const host = document.createElement('main');
	document.body.append(host);
	const markRead = vi.fn(async () => {});
	viewer = new PptxViewer(host, {
		editable,
		...(authorName ? { authorName } : {}),
		customization: {
			comments: { readState: { enabled, provider: { read: async () => [], markRead } } },
			slideChanges: { provider: { read: async () => [], markRead: seen } },
		},
	});
	viewer.store.set({
		slides: [
			{
				...base,
				id: 's1',
				elements: [ink as unknown as PptxElement],
				hidden: true,
				comments: [comment('mine', 'Ada', [comment('reply', 'Cara')]), comment('bob', 'Bob')],
			},
			{ ...base, id: 's2' },
		],
		currentSlide: 1,
	});
	viewer.renderer.renderAll();
	const markAll = () => host.querySelector('[data-ribbon-control="review.compare.markAllRead"]')!;
	return { host, viewer, markRead, markAll };
}

const text = (id: string) => document.getElementById(id)?.textContent?.trim();

describe('what the user has not read', () => {
	it('marks the thumbnail, the slide and the pane, and clears them in place', async () => {
		const { host, viewer, markRead, markAll } = mount();
		await vi.waitFor(() => expect(markAll().getAttribute('badge')).toBe('2'), LOADED);
		const thumb = host.querySelector('[data-pptx-slide-unread="true"]')!;
		expect(thumb.getAttribute('aria-describedby')!.split(' ').map(text)).toStrictEqual([
			'Hidden',
			'Slide has unread comments',
		]);

		viewer.goToSlide(0);
		viewer.openComments();
		expect(
			[...host.querySelectorAll('.pptx-comment-new')].map(
				(chip) => chip.parentElement!.firstElementChild!.textContent,
			),
		).toStrictEqual(['Cara', 'Bob']);
		// The first marker stands for a thread of the user's own with a new reply.
		const markers = [...host.querySelectorAll('.pptxv-stage-wrap [data-pptx-comment-marker]')];
		expect(markers.map((dot) => dot.getAttribute('data-pptx-comment-unread'))).toStrictEqual([
			'true',
			'true',
		]);
		expect(text(markers[0]!.getAttribute('aria-describedby')!)).toBe('Unread comment');

		const row = host.querySelector('[data-comment-id="bob"]')!;
		markAll().shadowRoot!.querySelector('button')!.click();
		expect(host.querySelector('[data-pptx-comment-unread], [data-pptx-slide-unread]')).toBeNull();
		expect(host.querySelector('.pptx-comment-new, .pptx-unread-label')).toBeNull();
		expect(host.contains(markers[0]!) && host.contains(row)).toBeTruthy();
		expect(host.querySelector('.pptxv-thumb')!.getAttribute('aria-describedby')).toBe(
			'pptx-hidden-slide-rail-0',
		);
		expect(markAll().hasAttribute('disabled')).toBeTruthy();
		await vi.waitFor(() => expect(markRead).toHaveBeenCalledOnce(), LOADED);
	});

	it('works in a read-only deck, and after the chrome is rebuilt', async () => {
		const { viewer, markAll } = mount(true, false);
		await vi.waitFor(() => expect(markAll().getAttribute('badge')).toBe('2'), LOADED);
		viewer.setLocale('en');
		expect(markAll().getAttribute('badge')).toBe('2');
		markAll().shadowRoot!.querySelector('button')!.click();
		expect(markAll().hasAttribute('disabled')).toBeTruthy();
	});

	it('knows a comment written here', async () => {
		const { viewer, markAll } = mount();
		await vi.waitFor(() => expect(markAll().getAttribute('badge')).toBe('2'), LOADED);
		viewer.editor.getEditActions().comments.addComment('Mine', undefined, undefined);
		await vi.waitFor(() => expect(markAll().getAttribute('badge')).toBe('2'), LOADED);
		expect(viewer.commentRead?.getSnapshot().unreadBySlide).toStrictEqual([2, 0]);
	});

	it('does not read out a comment written here as a new one', async () => {
		const { host, viewer, markAll } = mount(true, true, '');
		await vi.waitFor(() => expect(markAll().getAttribute('badge')).toBe('3'), LOADED);
		// The comments of the test deck were written after the viewer opened, so they were read out.
		const message = () => host.querySelector('[data-pptx-live-message="comments"]');
		message()?.remove();
		const { comments } = viewer.editor.getEditActions();
		const id = comments.addComment('Mine', undefined, undefined)!;
		comments.addCommentReply(id, 'Mine too', undefined);
		expect(message()).toBeNull();
		expect(markAll().getAttribute('badge')).toBe('3');
	});

	it.each(['openSlideSorter', 'openReadingView'] as const)(
		'waits while %s covers the slide, and goes on when it closes',
		async (open) => {
			const { host, viewer, markAll } = mount();
			await vi.waitFor(() => expect(markAll().getAttribute('badge')).toBe('2'), LOADED);
			viewer[open]();
			viewer.goToSlide(0);
			await new Promise((resolve) => setTimeout(resolve, 1200));
			expect(markAll().getAttribute('badge')).toBe('2');
			host.querySelector('[data-pptx-slide-sorter], [data-pptx-reading-view]')!.remove();
			await vi.waitFor(() => expect(markAll().hasAttribute('badge')).toBeFalsy(), {
				timeout: 3000,
			});
		},
	);

	it('shows nothing when the host has it off, and in the building blocks', () => {
		const { host, markAll } = mount(false);
		expect(host.querySelector('[data-pptx-comment-unread], [data-pptx-slide-unread]')).toBeNull();
		expect(markAll().getAttribute('title')).toBe('Unread comments are not marked here');

		const blocks = new BuildingBlocksViewer(document.createElement('div'), {}, () => false);
		expect(blocks.commentRead).toBeUndefined();
		blocks.destroy();
	});

	it('deletes the ink of the deck from the menu of Hide Ink', () => {
		const { host, viewer } = mount();
		host
			.querySelector<PptxUiRibbonSectionElement>(
				'pptx-ui-ribbon-section:has([data-ribbon-control="review.ink.hideInk"])',
			)!
			.runMenuRow('review.ink.deleteAll');
		expect(viewer.store.get().slides[0]!.elements).toStrictEqual([]);
	});
});

describe('slides that others changed', () => {
	it('marks the thumbnail until Mark All as Read, and lists it in Show Changes', async () => {
		const cleanups: (() => void)[] = [];
		const seen = vi.fn(async () => {});
		const { host, viewer, markAll } = mount(true, false, 'Ada', seen);
		const doc = new Y.Doc();
		writeSlidesToYDoc(viewer.store.get().slides, doc as never, {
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
			() => expect(host.querySelector('[data-pptx-slide-unread="changes"]')).not.toBeNull(),
			LOADED,
		);
		const show = host.querySelector('[data-ribbon-control="review.compare.showChanges"]')!;
		show.shadowRoot!.querySelector('button')!.click();
		await vi.waitFor(
			() => expect(host.querySelector('[data-pptx-slide-change="0"]')).not.toBeNull(),
			LOADED,
		);
		markAll().shadowRoot!.querySelector('button')!.click();
		expect(host.querySelector('[data-pptx-slide-unread]')).toBeNull();
		expect(host.querySelector('[data-pptx-slide-change]')).toBeNull();
		cleanups.forEach((cleanup) => cleanup());
	});
});
