/** Edits this person made that had not reached the room when a collaborator's change arrived. */
import { observeYDocSlides, readSlidesFromYDoc, reconcileSlidesInYDoc } from 'ooxml-ui/pptx';
import type { CollaborationConfig, YjsFactories } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import { createInitialViewerState, createStore } from '../state';
import { createCollaborationController } from './collaboration-controller';
import { createSlidesSync } from './collaboration-slides-sync';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
} as unknown as YjsFactories;
const slide = (id: string, notes?: string): PptxSlide =>
	({ id, elements: [], ...(notes ? { notes } : {}) }) as unknown as PptxSlide;

it('keeps an edit made while disconnected when the room changed meanwhile', () => {
	const doc = new Y.Doc();
	const config = { roomId: 'r', serverUrl: '', userName: 'A' } as CollaborationConfig;
	const store = createStore(createInitialViewerState());
	store.set({ slides: [slide('s1'), slide('s2'), slide('s3')] });
	let kept = 0;
	const sync = createSlidesSync(
		store,
		() => {},
		() => (kept += 1),
	);
	const flush = () => sync.flushLocalSlides(doc, factories, config, false);
	flush();
	observeYDocSlides(doc, (_events, transaction) => {
		if (transaction?.origin === 'peer') {
			sync.applyRemoteSlides(doc, config, true);
		}
	});

	store.set({ slides: [slide('s1', 'mine'), slide('s2'), slide('s3')] });
	reconcileSlidesInYDoc([slide('s1'), slide('s2', 'theirs')], doc, factories, 'peer');
	expect(kept).toBe(1);
	flush();

	const expected = [slide('s1', 'mine'), slide('s2', 'theirs')];
	expect(store.get().slides).toStrictEqual(expected);
	expect(readSlidesFromYDoc(doc)).toStrictEqual(expected);

	// Nothing of this person's is waiting: the room's slides are taken as they are.
	reconcileSlidesInYDoc([slide('s2')], doc, factories, 'peer');
	expect(kept).toBe(1);
	expect(store.get().slides).toStrictEqual([slide('s2')]);
	doc.destroy();
});

describe('a document the host shares', () => {
	const settle = async (): Promise<void> => {
		await Promise.resolve();
		await Promise.resolve();
	};

	async function share() {
		const doc = new Y.Doc();
		reconcileSlidesInYDoc([slide('s1'), slide('s2'), slide('s3')], doc, factories, 'host');
		const store = createStore(createInitialViewerState());
		store.set({ editable: true, slides: [slide('boot')] });
		const controller = createCollaborationController({
			store,
			getHandler: () => null,
			setEditable: (editable: boolean) => store.set({ editable }),
		} as unknown as Parameters<typeof createCollaborationController>[0]);
		let state: Record<string, unknown> = {};
		await controller.start({
			roomId: 'r',
			serverUrl: '',
			userName: 'A',
			role: 'collaborator',
			externalSession: {
				doc,
				awareness: {
					clientID: doc.clientID,
					getLocalState: () => state,
					setLocalState: (next: Record<string, unknown>) => (state = next),
					setLocalStateField: (key: string, value: unknown) => (state = { ...state, [key]: value }),
					getStates: () => new Map([[doc.clientID, state]]),
					on: () => {},
					off: () => {},
				},
				getSnapshot: () => ({ status: 'connected', synced: true }),
				subscribe: () => () => {},
			},
		} as unknown as CollaborationConfig);
		await settle();
		const room = (): PptxSlide[] => readSlidesFromYDoc(doc);
		const peerWrites = (...slides: PptxSlide[]): void =>
			reconcileSlidesInYDoc(slides, doc, factories, 'peer');
		const end = (): void => {
			controller.destroy();
			doc.destroy();
		};
		return { doc, store, controller, room, peerWrites, end };
	}

	it('keeps edits whose publishing failed when the room changes next', async () => {
		const { doc, store, room, peerWrites, end } = await share();
		expect(store.get().slides).toStrictEqual(room());
		const { transact } = doc;
		doc.transact = () => {
			throw new Error('refused');
		};
		expect(() => store.set({ slides: [slide('s1', 'mine'), slide('s2'), slide('s3')] })).toThrow(
			'refused',
		);
		doc.transact = transact;
		peerWrites(slide('s1'), slide('s2', 'theirs'));
		await settle();
		const expected = [slide('s1', 'mine'), slide('s2', 'theirs')];
		expect(store.get().slides).toStrictEqual(expected);
		expect(room()).toStrictEqual(expected);
		end();
	});

	it('shares a file opened during the session, whatever changed while it loaded', async () => {
		const { store, controller, room, peerWrites, end } = await share();
		controller.beginContentLoad('user');
		store.set({ slides: [slide('new1'), slide('new2')] });
		controller.notifyContentLoaded('user');
		await settle();
		expect(room()).toStrictEqual([slide('new1'), slide('new2')]);
		peerWrites(slide('new1', 'theirs'), slide('new2'));
		await settle();
		expect(store.get().slides).toStrictEqual([slide('new1', 'theirs'), slide('new2')]);
		end();
	});
});
