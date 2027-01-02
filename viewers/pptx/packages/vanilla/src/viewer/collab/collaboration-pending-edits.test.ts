/** Edits this person made that had not reached the room when a collaborator's change arrived. */
import { observeYDocSlides, readSlidesFromYDoc, reconcileSlidesInYDoc } from 'ooxml-ui/pptx';
import type { CollaborationConfig, YjsFactories } from 'ooxml-ui/pptx';
import type { PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { createGalleryActions } from '../editor/editor-gallery-actions';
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

const handler = {
	resolveStyleMatrixReferences: () => ({ shapeStyle: {} }),
	applyBackgroundStyleToSlides: (slides: PptxSlide[]) => ({
		slides: slides.map((item) => ({ ...item, backgroundColor: 'blue' })),
		templateElementsBySlideId: {},
	}),
};
const hover = { kind: 'backgroundStyle', styleIndex: 4, scope: 'all' } as const;
const filled = (backgroundColor: string, notes?: string): PptxSlide[] => [
	{ ...slide('s1', notes), backgroundColor },
];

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

it('reads the pictures of a layout that somebody gave a slide', async () => {
	const doc = new Y.Doc();
	const config = { roomId: 'r', serverUrl: '', userName: 'A' } as CollaborationConfig;
	const store = createStore(createInitialViewerState());
	const layoutPath = 'ppt/slideLayouts/slideLayout2.xml';
	const artwork = [{ id: 'layout-pic', type: 'picture' }] as unknown as PptxElement[];
	const source = {
		slideLayoutPath: () => undefined,
		followSlideLayout: vi.fn().mockResolvedValue(artwork),
	};
	store.set({ slides: [slide('s1')] });
	const sync = createSlidesSync(
		store,
		() => {},
		() => {},
		() => source,
	);
	sync.flushLocalSlides(doc, factories, config, false);
	reconcileSlidesInYDoc([slide('s1'), { ...slide('s2'), layoutPath }], doc, factories, 'peer');
	sync.applyRemoteSlides(doc, config, true);
	await vi.waitFor(() =>
		expect(store.get().templateElementsBySlideId).toStrictEqual({ s2: artwork }),
	);
	expect(source.followSlideLayout.mock.calls).toStrictEqual([['s2', layoutPath]]);
	// The layout came from the room: the slide has its path in this page's file from now on.
	const arrived = [{ id: 'layout-arrived', type: 'picture' }] as unknown as PptxElement[];
	source.followSlideLayout.mockResolvedValue(arrived);
	const here = 'ppt/slideLayouts/slideLayout12.xml';
	sync.adoptSlides([slide('s1'), { ...slide('s2'), layoutPath: here }], config, true);
	await vi.waitFor(() =>
		expect(store.get().templateElementsBySlideId).toStrictEqual({ s2: arrived }),
	);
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
		let snapshot = { status: 'connected', synced: true };
		let changed = (): void => {};
		const setSynced = (synced: boolean): void => {
			snapshot = { status: synced ? 'connected' : 'connecting', synced };
			changed();
		};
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
				getSnapshot: () => snapshot,
				subscribe: (listener: () => void) => {
					changed = listener;
					return () => {};
				},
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
		return { doc, store, controller, room, peerWrites, setSynced, end };
	}

	it('keeps a collaborator from being reverted by a Design gallery preview of the same field', async () => {
		const { store, room, peerWrites, setSynced, end } = await share();
		store.set({ slides: filled('red') });
		const design = createGalleryActions({
			store,
			ops: { pushHistory: () => {}, commitChange: () => {} },
			getHandler: () => handler as unknown as PptxHandler,
		} as unknown as Parameters<typeof createGalleryActions>[0]);
		design.previewRibbonGalleryResult(hover);
		expect(store.get().slides[0]!.backgroundColor).toBe('blue');
		peerWrites(...filled('green', 'theirs'));
		await settle();
		// The connection comes back while the preview still shows.
		setSynced(false);
		setSynced(true);
		await settle();
		expect(store.get().slides[0]).toMatchObject({ backgroundColor: 'blue', notes: 'theirs' });
		expect(room()).toMatchObject(filled('green', 'theirs'));
		design.endRibbonGalleryPreview();
		await settle();
		expect(store.get().slides).toMatchObject(filled('green', 'theirs'));
		expect(room()).toMatchObject(filled('green', 'theirs'));
		end();
	});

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
