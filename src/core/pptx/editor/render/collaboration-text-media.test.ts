import { expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import type { PptxSlide, TextPptxElement, TextSegment } from '../../index';
import { cloneSlide } from '../../core/utils/clone-utils';
import { applyLivePatch, MAX_LIVE_TEXT_LENGTH } from './collaboration-live-patch-target';
import { configureCollaborationMedia, YDOC_MEDIA_KEY } from './collaboration-media';
import { rebaseTextSegments } from './collaboration-rebase-text';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import {
	prepareSlidesForHostMedia,
	readSlidesFromYDoc,
	writeSlidesToYDoc,
	YDOC_SLIDES_KEY,
} from './collaboration-sync';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
};
const bytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4]);
const inline = `data:image/png;base64,${btoa(String.fromCharCode(...bytes))}`;
const id = 'a'.repeat(32);
const hosted = `ooxml-media:${id}`;
const run = (text: string, url?: string): TextSegment => ({
	text,
	style: url ? { textFillBlipUrl: url } : {},
});
const paragraph: TextSegment = { ...run('\n'), isParagraphBreak: true };
const textOf = (doc: Y.Doc) => readSlidesFromYDoc(doc)[0]!.elements[0] as TextPptxElement;
const wireText = (doc: Y.Doc) => {
	const slide = doc.getArray<Y.Map<unknown>>(YDOC_SLIDES_KEY).get(0);
	const element = (slide.get('elements') as Y.Array<Y.Map<unknown>>).get(0);
	return (element.get('textBody') as Y.Text).toDelta();
};
const wireFill = (doc: Y.Doc, text: string) => {
	const style = wireText(doc).find((op: { insert: string }) => op.insert === text)?.attributes?.s;
	return JSON.parse(style ?? '{}').textFillBlipUrl;
};

async function openTextRoom(segments: TextSegment[], preferDataUrls: boolean) {
	const doc = new Y.Doc();
	const peer = new Y.Doc();
	const element: TextPptxElement = {
		id: 'element',
		type: 'text',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		text: segments.map(({ text }) => text).join(''),
		textSegments: segments,
	};
	const slide: PptxSlide = { id: 'slide', slideNumber: 1, elements: [element] };
	doc.getMap(YDOC_MEDIA_KEY).set(id, { t: 'image/png', r: 'host-ref', n: bytes.length });
	writeSlidesToYDoc([slide], doc, factories);
	Y.applyUpdate(peer, Y.encodeStateAsUpdate(doc));
	const storeMedia = vi.fn(async () => 'new-host');
	configureCollaborationMedia(doc, {
		storage: 'host-only',
		storeMedia,
		loadMedia: async () => bytes,
		preferDataUrls,
	});
	try {
		await vi.waitFor(() =>
			expect(
				textOf(doc).textSegments?.find(({ text }) => text === 'Hosted')?.style.textFillBlipUrl,
			).toEqual(preferDataUrls ? inline : expect.stringMatching(/^blob:/u)),
		);
	} catch (error) {
		doc.destroy();
		peer.destroy();
		throw error;
	}
	return {
		doc,
		peer,
		storeMedia,
		close() {
			doc.destroy();
			peer.destroy();
		},
	};
}

it.each([
	['reconcile', false],
	['reconcile', true],
	['live', false],
	['live', true],
	['rebase', true],
] as const)(
	'keeps hosted and inline run provenance during %s (data URLs: %s)',
	async (mode, preferDataUrls) => {
		const breaks = mode === 'live' ? [paragraph] : [];
		const room = await openTextRoom(
			[
				run('Inline prefix ', inline),
				...breaks,
				run('Hosted', hosted),
				...breaks,
				{ ...run('Inline suffix', inline), style: { textFillBlipUrl: inline, italic: true } },
			],
			preferDataUrls,
		);
		try {
			const { doc, peer, storeMedia } = room;
			const newline = mode === 'live' ? '\n' : '';
			expect(wireFill(doc, 'Hosted')).toBe(hosted);
			for (const prefix of ['I ', 'More plain text inserted here before the later runs: ']) {
				const value = `${prefix}${newline}Hosted${newline}Inline suffix`;
				if (mode === 'live') {
					const source = textOf(doc);
					doc.transact(() =>
						applyLivePatch(
							doc,
							factories,
							{
								slideId: 'slide',
								elementId: 'element',
								text: { value, source },
							},
							MAX_LIVE_TEXT_LENGTH,
						),
					);
				} else {
					// The history clone and a shallow formatting edit both preserve field provenance.
					const slide = cloneSlide(readSlidesFromYDoc(doc)[0]!);
					const element = slide.elements[0] as TextPptxElement;
					const [first, ...survivors] = element.textSegments!;
					element.text = value;
					const edited = [{ ...first!, text: prefix, style: { ...first!.style } }, ...survivors];
					element.textSegments =
						mode === 'rebase'
							? rebaseTextSegments(element.textSegments!, edited, textOf(doc).textSegments!)
							: edited;
					await prepareSlidesForHostMedia([slide], doc);
					reconcileSlidesInYDoc([slide], doc, factories);
				}
				expect(
					wireText(doc)
						.map((op: { insert: string }) => op.insert)
						.join(''),
				).toBe(value);
				expect(wireFill(doc, prefix)).toBe(inline);
				expect(wireFill(doc, 'Hosted')).toBe(hosted);
				expect(wireFill(doc, 'Inline suffix')).toBe(inline);
				Y.applyUpdate(peer, Y.encodeStateAsUpdate(doc));
				const fills = textOf(peer)
					.textSegments!.filter(({ isParagraphBreak }) => !isParagraphBreak)
					.map(({ style }) => style.textFillBlipUrl);
				expect(fills).toEqual([inline, hosted, inline]);
			}
			expect(storeMedia).not.toHaveBeenCalled();
		} finally {
			room.close();
		}
	},
);
