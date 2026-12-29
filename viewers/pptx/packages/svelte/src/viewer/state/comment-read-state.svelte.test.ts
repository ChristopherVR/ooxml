import {
	EMPTY_RESOLVED_CUSTOMIZATION,
	registerPptxWebControls,
	registerSharedSlideRoom,
	writeSlidesToYDoc,
} from 'ooxml-ui/pptx';
import type { PptxComment, PptxElement } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { EditorState } from '../editor/editor-state.svelte';
import CommentReadHarness from './CommentReadHarness.svelte';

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

function mountViewer(enabled = true, editable = true, seen = vi.fn(async () => {})) {
	const editor = new EditorState({
		getCurrent: () => 0,
		getHandler: () => null,
		getAuthorName: () => 'Ada',
	});
	editor.editable = editable;
	editor.slides = [
		{
			id: 's1',
			rId: 's1',
			slideNumber: 1,
			elements: [ink as unknown as PptxElement],
			hidden: true,
			comments: [comment('mine', 'Ada', [comment('reply', 'Cara')]), comment('bob', 'Bob')],
		},
	];
	const markRead = vi.fn(async () => {});
	const target = document.createElement('div');
	document.body.append(target);
	const instance = mount(CommentReadHarness, {
		target,
		props: {
			editor,
			customization: {
				...EMPTY_RESOLVED_CUSTOMIZATION,
				commentReadState: { enabled, provider: { read: async () => [], markRead } },
				slideChanges: { enabled: true, provider: { read: async () => [], markRead: seen } },
			},
		},
	});
	flushSync();
	cleanups.push(() => {
		void unmount(instance);
		target.remove();
	});
	const markAll = () => target.querySelector('[data-ribbon-control="review.compare.markAllRead"]')!;
	const loaded = () =>
		vi.waitFor(() => {
			flushSync();
			expect(markAll().getAttribute('badge')).toBe('2');
		}, LOADED);
	return { target, editor, markRead, markAll, loaded };
}

const text = (id: string) => document.getElementById(id)?.textContent?.trim();

describe('what the user has not read', () => {
	it('marks the pane, the slide and the thumbnail, and clears them at once', async () => {
		const { target, markAll, markRead, loaded } = mountViewer(true, false);
		await loaded();
		expect(
			[...target.querySelectorAll('.pptx-comment-new')].map(
				(chip) => chip.parentElement!.querySelector('strong')!.textContent,
			),
		).toStrictEqual(['Cara', 'Bob']);
		// The first marker stands for a thread of the user's own with a new reply.
		const markers = [...target.querySelectorAll('[data-pptx-comment-marker]')];
		expect(markers.map((dot) => dot.getAttribute('data-pptx-comment-unread'))).toStrictEqual([
			'true',
			'true',
		]);
		expect(text(markers[0]!.getAttribute('aria-describedby')!)).toBe('Unread comment');
		const thumb = target.querySelector('[data-pptx-slide-unread="true"]')!;
		expect(thumb.getAttribute('aria-describedby')!.split(' ').map(text)).toStrictEqual([
			'Hidden',
			'Slide has unread comments',
		]);

		// A read-only deck too.
		markAll().shadowRoot!.querySelector('button')!.click();
		flushSync();
		expect(target.querySelector('[data-pptx-comment-unread], [data-pptx-slide-unread]')).toBeNull();
		expect(markAll().hasAttribute('disabled')).toBeTruthy();
		await vi.waitFor(() => expect(markRead).toHaveBeenCalledOnce(), LOADED);
	});

	it('knows a comment written here', async () => {
		const { target, editor, loaded } = mountViewer();
		await loaded();
		const draft = target.querySelector<HTMLTextAreaElement>('[data-pptx-comment-draft]')!;
		draft.value = 'Mine';
		draft.dispatchEvent(new Event('input', { bubbles: true }));
		flushSync();
		target.querySelector<HTMLButtonElement>('[data-pptx-comment-post]')!.click();
		flushSync();
		expect(editor.slides[0]!.comments).toHaveLength(3);
		await loaded();
	});

	it('shows nothing when the host has it off', () => {
		const { target, markAll } = mountViewer(false);
		expect(target.querySelector('[data-pptx-comment-unread], [data-pptx-slide-unread]')).toBeNull();
		expect(markAll().getAttribute('title')).toBe('Unread comments are not marked here');
	});

	it('deletes the ink of the deck from the menu of Hide Ink', () => {
		const { target, editor } = mountViewer();
		target.querySelector('pptx-ui-ribbon-section')!.runMenuRow('review.ink.deleteAll');
		expect(editor.slides[0]!.elements).toStrictEqual([]);
	});
});

describe('slides that others changed', () => {
	it('marks the thumbnail until Mark All as Read', async () => {
		const seen = vi.fn(async () => {});
		const { target, editor, markAll } = mountViewer(true, false, seen);
		const doc = new Y.Doc();
		writeSlidesToYDoc(editor.slides, doc as never, {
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
		await vi.waitFor(() => {
			flushSync();
			expect(target.querySelector('[data-pptx-slide-unread="changes"]')).not.toBeNull();
		}, LOADED);
		const thumb = target.querySelector('[data-pptx-slide-unread="changes"]')!;
		expect(thumb.getAttribute('aria-describedby')!.split(' ').map(text)).toContain(
			'Slide has unread changes and comments',
		);
		markAll().shadowRoot!.querySelector('button')!.click();
		flushSync();
		expect(target.querySelector('[data-pptx-slide-unread]')).toBeNull();
	});
});
