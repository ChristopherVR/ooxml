// @vitest-environment happy-dom
/**
 * The room carries the deck's media, and linked content follows this viewer's own setting:
 * the hook hands the room the URLs the viewer plays its video from, and reads the room's
 * slides with the viewer's remote content setting.
 */
import { configureViewerCollaborationMedia, writeSlidesToYDoc } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import type { PptxSlide } from 'pptx-viewer-core';
import React, { act, useState } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { sharedLayoutRoom } from '../../../../../shared/test-utils/shared-layout-room.mjs';
import { useYjsDocumentSync } from './useYjsDocumentSync';

const VIDEO_PATH = 'ppt/media/media1.mp4';
const PLAYED_FROM = 'blob:http://localhost/played-video';

const deck = (...elements: unknown[]): PptxSlide[] =>
	[{ id: 's1', rId: 'rId2', slideNumber: 1, elements }] as unknown as PptxSlide[];

let root: Root;
let container: HTMLDivElement;
let doc: Y.Doc;

function Probe({ initial, handler }: { initial: PptxSlide[]; handler?: PptxHandler }): null {
	const [slides, setSlides] = useState(initial);
	useYjsDocumentSync({
		doc,
		slides,
		setSlides,
		isConnected: true,
		isSynced: true,
		templateElementsBySlideId: {},
		mediaDataUrls: new Map([[VIDEO_PATH, PLAYED_FROM]]),
		getHandler: () => handler,
	});
	return null;
}

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
	doc = new Y.Doc();
});

afterEach(() => {
	act(() => root.unmount());
	doc.destroy();
	container.remove();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
});

describe('collaboration media in the React binding', () => {
	it('shares an embedded video as a media token, never the URL it plays from', async () => {
		const video = { id: 'vid', type: 'media', mediaType: 'video', mediaPath: VIDEO_PATH };
		await act(async () => root.render(<Probe initial={deck(video)} />));
		await vi.waitFor(() => expect(doc.getArray('pptx:slides')).toHaveLength(1));
		const assets = doc.getMap('pptx:assets').toJSON() as Record<string, string>;
		expect(assets[JSON.stringify(['s1', 'vid', 'mediaData'])]).toMatch(
			/^ooxml-media:[0-9a-f]{32}$/u,
		);
		expect(JSON.stringify(doc.toJSON())).not.toContain('blob:');
	});

	it('takes the layouts its file lacks out of the room', async () => {
		const room = await sharedLayoutRoom(
			PptxHandler,
			{ configureViewerCollaborationMedia, writeSlidesToYDoc },
			Y,
		);
		doc.destroy();
		({ doc } = room);
		await act(async () => root.render(<Probe initial={[]} handler={room.handler} />));
		const part = await act(() => room.arrived());
		expect(room.addSharedLayout).toHaveBeenCalledOnce();
		expect(room.handler.copySource()?.files).toHaveProperty([part]);
		act(() => root.render(null));
		room.dispose();
	});
});
