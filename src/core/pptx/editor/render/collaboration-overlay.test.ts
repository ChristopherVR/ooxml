import JSZip from 'jszip';
import { PptxHandler, PresentationBuilder } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { encodeAwarenessUpdate } from 'y-protocols/awareness';
import * as Y from 'yjs';

import { openPptxOverlay, type PptxOverlay } from './collaboration-overlay';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { readSlidesFromYDoc, type YDocLike } from './collaboration-sync';
import { createSlideClipboardDeck } from '../../__tests__/helpers/slide-clipboard-deck';

const sessions: PptxOverlay[] = [];
afterEach(() => {
	for (const s of sessions.splice(0)) s.destroy();
});

async function open(source: Uint8Array, room: Y.Doc, initialize = false, maxBytes?: number) {
	const overlay = await openPptxOverlay({ source, room, initialize, maxBytes, onError: vi.fn() });
	sessions.push(overlay);
	return overlay;
}
function clone(room: Y.Doc) {
	const peer = new Y.Doc();
	Y.applyUpdate(peer, Y.encodeStateAsUpdate(room));
	return peer;
}
const factories = {
	createArray: () => new Y.Array(),
	createMap: () => new Y.Map(),
	createText: () => new Y.Text(),
};
const editor = (s: PptxOverlay) => s.doc as unknown as YDocLike;

function edit(s: PptxOverlay, text: string) {
	const slides = readSlidesFromYDoc(editor(s));
	const shape = slides[0]!.elements[0]!;
	if (!('textSegments' in shape) || !shape.textSegments?.length) throw new Error('No title');
	shape.text = text;
	shape.textSegments[0]!.text = text;
	reconcileSlidesInYDoc(slides, editor(s), factories);
}

describe('PowerPoint base overlays', () => {
	it('merges the first simultaneous edits and exports after a cold restart', async () => {
		const source = new Uint8Array(await createSlideClipboardDeck(true));
		const room = new Y.Doc();
		const a = await open(source, room, true);
		const other = clone(room);
		const b = await open(source.slice(), other);
		expect(a.doc.clientID).not.toBe(b.doc.clientID);
		expect(readSlidesFromYDoc(editor(b))[0]!.elements).toContainEqual(
			expect.objectContaining({ imageData: expect.stringMatching(/^data:image\/png;base64,/u) }),
		);
		edit(a, 'Hi Source copied');
		edit(b, 'Source copied!');
		Y.applyUpdate(room, Y.encodeStateAsUpdate(other));
		Y.applyUpdate(other, Y.encodeStateAsUpdate(room));
		expect(readSlidesFromYDoc(editor(a))).toEqual(readSlidesFromYDoc(editor(b)));
		a.destroy();
		b.destroy();
		const recovered = await open(source, clone(room));
		const slides = readSlidesFromYDoc(editor(recovered));
		expect(slides[0]!.elements[0]).toMatchObject({ text: 'Hi Source copied!' });
		const writer = new PptxHandler();
		await writer.load(source.slice().buffer);
		const saved = await writer.save(slides);
		const parsed = await new PptxHandler().load(Uint8Array.from(saved).buffer);
		expect(parsed.slides[0]!.elements[0]).toMatchObject({ text: 'Hi Source copied!' });
		expect(parsed.slides[0]!.notes).toContain('Source rich speaker notes');
		const original = await JSZip.loadAsync(source);
		const exported = await JSZip.loadAsync(saved);
		const files = original.file(/^ppt\/media\//u);
		expect(files.length).toBeGreaterThan(0);
		for (const file of files) {
			expect(await exported.file(file.name)?.async('uint8array')).toEqual(
				await file.async('uint8array'),
			);
		}
		await expect(open(new Uint8Array(saved), clone(room))).rejects.toThrow(/base/u);
	});

	it('resolves package backgrounds without page-local media tokens', async () => {
		const { handler, data, createSlide } = await PresentationBuilder.create();
		const backgroundImage =
			'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz0AAAAASUVORK5CYII=';
		data.slides = [{ ...createSlide('Blank').build(), backgroundImage }];
		const source = new Uint8Array(await handler.save(data.slides));
		const room = new Y.Doc();
		const a = await open(source, room, true);
		const b = await open(source, clone(room));
		for (const peer of [a, b]) {
			expect(readSlidesFromYDoc(editor(peer))[0]?.backgroundImage).toBe(backgroundImage);
		}
	});

	it('keeps untouched text off the wire and restores slide order, inserts and deletions', async () => {
		const { handler, data, createSlide } = await PresentationBuilder.create();
		for (let i = 0; i < 40; i++)
			data.slides.push(
				createSlide('Blank')
					.addText(i === 0 ? 'Title' : 'Untouched'.repeat(500))
					.build(),
			);
		const source = new Uint8Array(await handler.save(data.slides));
		const room = new Y.Doc();
		const a = await open(source, room, true);
		expect(Y.encodeStateAsUpdate(room).length).toBeLessThan(512);
		edit(a, 'Title 2');
		expect(Y.encodeStateAsUpdate(room).length).toBeLessThan(4096);
		const slides = readSlidesFromYDoc(editor(a));
		const last = slides.pop()!;
		slides.splice(1, 1);
		slides.unshift(last);
		slides.push({ id: 'new', slideNumber: 40, elements: [] });
		reconcileSlidesInYDoc(slides, editor(a), factories);
		const reopened = await open(source, clone(room));
		expect(readSlidesFromYDoc(editor(reopened)).map((s) => s.id)).toEqual(slides.map((s) => s.id));
	});

	it('passes the host connection through and withdraws readiness on an unsaved edit', async () => {
		const source = new Uint8Array(await createSlideClipboardDeck(false));
		const room = new Y.Doc();
		const a = await open(source, room, true, 1);
		const unsubscribe = vi.fn();
		const session = a.session({
			getSnapshot: () => ({ status: 'connected', synced: true }),
			subscribe: () => unsubscribe,
		});
		expect(session.awareness.clientID).toBe(session.doc.clientID);
		expect(encodeAwarenessUpdate(a.awareness, [room.clientID]).length).toBeGreaterThan(0);
		expect(session.getSnapshot().synced).toBe(true);
		const listener = vi.fn();
		const off = session.subscribe(listener);
		edit(a, 'Changed');
		expect(listener).toHaveBeenCalledOnce();
		expect(session.getSnapshot()).toEqual({ status: 'error', synced: false });
		a.destroy();
		expect(unsubscribe).toHaveBeenCalledOnce();
		off();
		expect(unsubscribe).toHaveBeenCalledOnce();
	});
});
