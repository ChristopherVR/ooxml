/**
 * The room carries the deck's media, and linked content follows this viewer's own setting:
 * the composable hands the room the URLs the viewer plays its video from, and reads the
 * room's slides with the viewer's remote content setting.
 */
import { configureViewerCollaborationMedia, writeSlidesToYDoc } from 'ooxml-ui/pptx';
import type { CollaborationConfig, ExternalCollaborationSession } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { effectScope, ref } from 'vue';
import * as Y from 'yjs';

import { sharedLayoutRoom } from '../../../../shared/test-utils/shared-layout-room.mjs';
import { useCollaboration } from './useCollaboration';

const VIDEO_PATH = 'ppt/media/media1.mp4';
const PLAYED_FROM = 'blob:http://localhost/played-video';

const deck = (...elements: unknown[]): PptxSlide[] =>
	[{ id: 's1', rId: 'rId2', slideNumber: 1, elements }] as unknown as PptxSlide[];

const cleanup: (() => void)[] = [];
afterEach(() => {
	for (const dispose of cleanup.splice(0).reverse()) {
		dispose();
	}
});

function hostSession(doc: Y.Doc): ExternalCollaborationSession {
	let local: Record<string, unknown> | null = { user: 'host' };
	return {
		doc,
		awareness: {
			clientID: doc.clientID,
			getLocalState: () => local,
			setLocalState: (state) => {
				local = state;
			},
			setLocalStateField: (field, value) => {
				local = { ...local, [field]: value };
			},
			getStates: () => new Map(local ? [[doc.clientID, local]] : []),
			on: () => {},
			off: () => {},
		},
		getSnapshot: () => ({ status: 'connected', synced: true }),
		subscribe: () => () => {},
	};
}

async function share(initial: PptxSlide[], doc: Y.Doc, handler?: PptxHandler) {
	const scope = effectScope();
	cleanup.push(() => scope.stop());
	const slides = ref(initial);
	const collab = scope.run(() =>
		useCollaboration({
			slides,
			onRemoteSlides: (next) => {
				slides.value = next;
			},
			getMediaDataUrls: () => new Map([[VIDEO_PATH, PLAYED_FROM]]),
			getHandler: () => handler,
		}),
	)!;
	const config: CollaborationConfig = {
		roomId: 'media-room',
		serverUrl: '',
		userName: 'Ada',
		externalSession: hostSession(doc),
	};
	await collab.start(config);
	return slides;
}

describe('collaboration media in the Vue binding', () => {
	it('shares an embedded video as a media token, never the URL it plays from', async () => {
		const doc = new Y.Doc();
		cleanup.push(() => doc.destroy());
		const video = { id: 'vid', type: 'media', mediaType: 'video', mediaPath: VIDEO_PATH };
		await share(deck(video), doc);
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
		cleanup.push(room.dispose);
		await share([], room.doc, room.handler);
		const part = await room.arrived();
		expect(room.addSharedLayout).toHaveBeenCalledOnce();
		expect(room.handler.copySource()?.files).toHaveProperty([part]);
	});
});
