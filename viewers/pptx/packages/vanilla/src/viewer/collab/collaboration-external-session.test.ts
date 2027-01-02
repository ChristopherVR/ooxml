import { resolve } from 'node:path';

import { createCollabSession, createMemoryHub, transportProvider } from 'ooxml-core/collab';
import {
	preparePackageSlides,
	writeSlidesToYDoc,
} from 'ooxml-core/pptx/editor/render/collaboration-sync';
import type {
	CollaborationConfig,
	CollaborationState,
	ExternalCollaborationSession,
	ExternalCollaborationSnapshot,
	ProgressiveDeckController,
} from 'ooxml-ui/pptx';
import {
	readSlidesFromYDoc,
	reconcileSlidesInYDoc,
	resolveCollaborationConfig,
	YDOC_MEDIA_KEY,
} from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import {
	holdPresentationAsset,
	presentationLoadFixtures,
} from '../../../../shared/test-utils/presentation-load.mjs';
import {
	holdPresentationParse,
	longPresentation,
} from '../../../../shared/test-utils/progressive-load.mjs';
import { createPptxViewer, PptxViewer } from '../PptxViewer';
import { createInitialViewerState, createStore } from '../state';
import { createCollaborationController } from './collaboration-controller';
import { createCollabProvider } from './collaboration-provider';

vi.mock(import('./collaboration-provider'), () => ({ createCollabProvider: vi.fn() }));

/**
 * The package-backed room from its one definition, next to the core tests. Loaded at run time
 * rather than imported, because this package's type check (`rootDir: src`) cannot follow an
 * import out of the package.
 */
const PACKAGE_ROOM_HELPER = resolve(
	process.cwd(),
	'../../../../src/core/pptx/__tests__/helpers/package-collaboration.ts',
);
const { editableDeck, otherPixel, pixel, restorePackageRoom } = (await import(
	/* @vite-ignore */ PACKAGE_ROOM_HELPER
)) as {
	editableDeck(count: number): Promise<Uint8Array>;
	otherPixel: string;
	pixel: string;
	restorePackageRoom(): Promise<{
		content: Uint8Array;
		slide: PptxSlide;
		doc: Y.Doc;
		config: CollaborationConfig;
		dispose(): void;
	}>;
};

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
};
const slide = (id: string): PptxSlide => ({ id, elements: [] }) as unknown as PptxSlide;

function host(synced = false) {
	const doc = new Y.Doc();
	const destroy = vi.spyOn(doc, 'destroy');
	let state: Record<string, unknown> | null = { hostField: 'kept', presence: { userName: 'Host' } };
	let snapshot: ExternalCollaborationSnapshot = { status: 'connecting', synced };
	const listeners = new Set<() => void>();
	const events = new Map<string, Set<() => void>>();
	const unsubscribe = vi.fn();
	const awareness = {
		clientID: doc.clientID,
		destroy: vi.fn(),
		getLocalState: () => state,
		setLocalState: (next: Record<string, unknown> | null) => {
			state = next;
		},
		setLocalStateField: (key: string, value: unknown) => {
			state = { ...state, [key]: value };
		},
		getStates: () => new Map(state ? [[doc.clientID, state]] : []),
		on: (event: string, callback: () => void) => {
			if (!events.has(event)) {
				events.set(event, new Set());
			}
			events.get(event)!.add(callback);
		},
		off: (event: string, callback: () => void) => {
			events.get(event)?.delete(callback);
		},
	};
	const session: ExternalCollaborationSession = {
		doc,
		awareness,
		getSnapshot: () => snapshot,
		subscribe(listener) {
			listeners.add(listener);
			return () => {
				listeners.delete(listener);
				unsubscribe();
			};
		},
	};
	return {
		doc,
		session,
		awareness,
		destroy,
		unsubscribe,
		events,
		update(next: ExternalCollaborationSnapshot) {
			snapshot = next;
			listeners.forEach((listener) => listener());
		},
		seed(id: string) {
			reconcileSlidesInYDoc([slide(id)], doc, factories, 'host');
		},
	};
}

function build(onStateChange?: (state: CollaborationState) => void) {
	const store = createStore(createInitialViewerState());
	store.set({ editable: true, slides: [slide('placeholder')] });
	const collab = createCollaborationController({
		store,
		getHandler: () => null,
		setEditable: (editable) => store.set({ editable }),
		...(onStateChange ? { onStateChange } : {}),
	});
	return { collab, store };
}

function config(
	session: ExternalCollaborationSession,
	role: CollaborationConfig['role'] = 'collaborator',
): CollaborationConfig {
	return {
		roomId: 'external-room',
		serverUrl: 'ws://unused.invalid',
		userName: 'Viewer',
		role,
		externalSession: session,
	};
}

afterEach(() => {
	vi.useRealTimers();
	vi.clearAllMocks();
});

describe('host-owned Vanilla collaboration', () => {
	it('keeps a borrowed session usable when its host has an opaque origin', async () => {
		const origin = vi.spyOn(window.location, 'origin', 'get').mockReturnValue('null');
		const room = host(true);
		const container = document.createElement('div');
		document.body.appendChild(container);
		const viewer = createPptxViewer(container, { editable: true });
		try {
			await viewer.startCollaboration(config(room.session));
			expect(viewer.getMode()).toBe('edit');
			(viewer as PptxViewer).openShare();
			expect(
				[...document.querySelectorAll<HTMLInputElement>('input[readonly]')].map(
					(input) => input.value,
				),
			).toContain('external-room');
		} finally {
			viewer.destroy();
			room.doc.destroy();
			container.remove();
			origin.mockRestore();
		}
	});

	it('releases a pending native composition when its chrome is forcibly detached', async () => {
		const room = host(true);
		const container = document.createElement('div');
		document.body.appendChild(container);
		const viewer = createPptxViewer(container, { editable: true });
		const concrete = viewer as PptxViewer;
		reconcileSlidesInYDoc(
			[
				{
					id: 's1',
					rId: 'r1',
					slideNumber: 1,
					elements: [
						{
							id: 'text',
							type: 'text',
							x: 10,
							y: 10,
							width: 200,
							height: 50,
							text: 'Body',
							textSegments: [{ text: 'Body', style: {} }],
						},
					],
				},
			],
			room.doc,
			factories,
		);
		try {
			await viewer.startCollaboration(config(room.session));
			container
				.querySelector('[data-pptx-viewport] [data-element-id="text"]')!
				.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
			const surface = container.querySelector<HTMLElement>('[data-inline-editor]')!;
			expect(surface).not.toBeNull();
			surface.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }));
			const remove = vi.spyOn(surface, 'removeEventListener');
			concrete.editor.detachChrome();
			expect(surface.isConnected).toBeFalsy();
			expect(remove).toHaveBeenCalledWith('compositionend', expect.any(Function));
			expect(readSlidesFromYDoc(room.doc)[0].elements[0]).toMatchObject({ text: 'Body' });
		} finally {
			viewer.destroy();
			room.doc.destroy();
			container.remove();
		}
	});

	it('keeps a later host edit-permission change when readiness resumes', async () => {
		const room = host(true);
		const container = document.createElement('div');
		document.body.appendChild(container);
		const viewer = createPptxViewer(container, { editable: true });
		try {
			await viewer.startCollaboration(config(room.session));
			room.update({ status: 'disconnected', synced: false });
			expect(viewer.getMode()).toBe('preview');
			viewer.setEditable(true);
			expect(viewer.getMode()).toBe('preview');
			viewer.setEditable(false);
			room.update({ status: 'connected', synced: true });
			expect(viewer.getMode()).toBe('preview');
			viewer.setEditable(true);
			expect(viewer.getMode()).toBe('edit');
		} finally {
			viewer.destroy();
			container.remove();
		}
	}, 15000);

	it('blocks editing while unsynced but permits host-authorized offline edits', async () => {
		const room = host();
		const { collab, store } = build();
		await collab.start(config(room.session));
		expect(store.get().editable).toBeFalsy();
		room.update({ status: 'connected', synced: true });
		expect(store.get().editable).toBeTruthy();
		room.update({ status: 'disconnected', synced: true });
		expect(store.get().editable).toBeTruthy();
		room.update({ status: 'connected', synced: false });
		expect(store.get().editable).toBeFalsy();
		collab.destroy();
		expect(store.get().editable).toBeTruthy();
	});

	it('reports the shared CollaborationState for a host-owned session, then the off state', async () => {
		const room = host(true);
		room.update({ status: 'connected', synced: true });
		const states: CollaborationState[] = [];
		const { collab, store } = build((state) => states.push(state));
		expect(collab.getState()).toMatchObject({ active: false, status: 'off', people: [] });
		await collab.start(config(room.session));
		const remote = {
			clientId: 99,
			userName: 'Bo',
			userColor: '#ef4444',
			activeSlideIndex: 0,
			cursorX: 1,
			cursorY: 1,
			lastUpdated: new Date().toISOString(),
		};
		store.set({ remotePresences: [remote] });
		const state = states.at(-1);
		expect(state).toMatchObject({
			active: true,
			roomId: 'external-room',
			status: 'connected',
			synced: true,
		});
		expect(state?.people).toStrictEqual([
			expect.objectContaining({ clientId: room.doc.clientID, name: 'Viewer', self: true }),
			expect.objectContaining({ clientId: 99, name: 'Bo', self: false }),
		]);
		expect(collab.getState()).toStrictEqual(state);
		const count = states.length;
		store.set({ remotePresences: [{ ...remote }] });
		expect(states.length).toBe(count);
		collab.stop();
		expect(states.at(-1)).toMatchObject({
			active: false,
			roomId: undefined,
			status: 'off',
			synced: false,
			people: [],
		});
		collab.destroy();
	});

	it('leaves a borrowed session attached after cancelled beforeunload', async () => {
		const room = host(true);
		const { collab } = build();
		await collab.start(config(room.session));
		window.dispatchEvent(new Event('beforeunload', { cancelable: true }));
		expect(collab.isActive()).toBeTruthy();
		window.dispatchEvent(new Event('pagehide'));
		expect(collab.isActive()).toBeFalsy();
		expect(room.destroy).not.toHaveBeenCalled();
		collab.destroy();
	});

	it('borrows a shared-contract CollabSession passed as collaboration.session', async () => {
		const hub = createMemoryHub();
		const shared = createCollabSession({
			roomId: 'shared-room',
			provider: transportProvider({ transport: hub.createTransport('shared-room') }),
			user: { name: 'Ada' },
			heartbeatMs: 0,
		});
		const destroy = vi.spyOn(shared.doc, 'destroy');
		const { collab } = build();
		await collab.start({ session: shared, user: { name: 'Bo' }, intent: 'join' });
		expect(collab.isActive()).toBeTruthy();
		expect(collab.getConfig()).toMatchObject({
			roomId: 'shared-room',
			userName: 'Bo',
			sessionIntent: 'join',
		});
		expect(collab.getConfig()?.externalSession?.doc).toBe(shared.doc);
		collab.stop();
		expect(collab.isActive()).toBeFalsy();
		expect(destroy).not.toHaveBeenCalled();
		collab.destroy();
		shared.destroy();
	});

	it.each([
		['viewer', 'before'],
		['viewer', 'after'],
		['viewer', 'across'],
		['collaborator', 'before'],
		['collaborator', 'after'],
		['collaborator', 'across'],
	] as const)(
		'paints the restored package room for a %s loading %s joining',
		async (role, order) => {
			const source = await editableDeck(2);
			const room = host(true);
			const creator = new Y.Doc();
			const handler = new PptxHandler();
			const container = document.createElement('div');
			document.body.appendChild(container);
			const viewer = createPptxViewer(container, {
				editable: true,
				googleFonts: false,
			}) as PptxViewer;
			let release: (() => void) | undefined;
			let pending: Promise<void> | undefined;
			try {
				const original = await handler.load(source.slice().buffer);
				const seed = preparePackageSlides(original.slides, source, 0);
				if (typeof seed === 'string') throw new Error(seed);
				expect(seed).toHaveLength(2);
				// The persisted room deleted slide 1; the package still starts with it.
				writeSlidesToYDoc(seed.slice(1), creator, factories);
				const persisted = Y.encodeStateAsUpdate(creator);
				Y.applyUpdate(room.doc, persisted);
				const [share] = readSlidesFromYDoc(room.doc);
				const picture = share.elements.find((element) => element.type === 'picture');
				expect(picture).toMatchObject({ imagePath: expect.any(String) });
				expect(picture?.imageData).toBeUndefined();
				expect(share.backgroundImagePath).toBeTruthy();
				expect(share.backgroundImage).toBeUndefined();
				if (order === 'before') {
					await viewer.loadFile(source);
					expect(viewer.getSlides()).toHaveLength(2);
				} else if (order === 'across') {
					const response = new Promise<Response>((resolve) => {
						release = () => resolve(new Response(source.slice().buffer));
					});
					const fetch = vi.fn(() => response);
					vi.stubGlobal('fetch', fetch);
					pending = viewer.loadUrl('https://backing.invalid/deck.pptx');
					expect(fetch).toHaveBeenCalledOnce();
				}
				await viewer.startCollaboration({
					...config(room.session, role),
					packageBackedMedia: true,
				});
				expect(viewer.getSlides()).toEqual([share]);
				const { currentSlide, deckLoad } = viewer.store.get();
				if (order === 'after') await viewer.loadFile(source);
				release?.();
				await pending;
				expect(viewer.getSlides()).toEqual([share]);
				expect(viewer.store.get()).toMatchObject({ currentSlide, deckLoad });
				const stage = () => container.querySelector('[data-pptx-viewport]');
				await expect.poll(() => stage()?.textContent).toContain('Title 2');
				expect(stage()?.textContent).not.toContain('Title 1');
				await expect
					.poll(() =>
						stage()?.querySelector(`[data-element-id="${picture?.id}"] img`)?.getAttribute('src'),
					)
					.toMatch(/^(?:blob:|data:image\/)/u);
				await expect
					.poll(() => stage()?.querySelector('[style*="background-image"]')?.getAttribute('style'))
					.toMatch(/url\(["']?(?:blob:|data:image\/)/u);
				expect(viewer.getSlides()).toEqual([share]);
				expect(Y.encodeStateAsUpdate(room.doc)).toEqual(persisted);
			} finally {
				viewer.destroy();
				release?.();
				await pending;
				if (order === 'across') vi.unstubAllGlobals();
				handler.dispose();
				creator.destroy();
				room.doc.destroy();
				container.remove();
			}
		},
	);

	it.each(['no previous', 'completed progressive', 'pending progressive'] as const)(
		'resolves audio from an attached room package (%s load)',
		async (previous) => {
			const { first: audio } = await presentationLoadFixtures(PptxHandler, 'media');
			const long = previous === 'no previous' ? undefined : await longPresentation(PptxHandler);
			const seedReader = new PptxHandler();
			const room = host(true);
			const container = document.body.appendChild(document.createElement('div'));
			const onPartialLoad = vi.fn();
			const viewer = createPptxViewer(container, {
				editable: true,
				googleFonts: false,
				autosave: false,
				onPartialLoad,
			}) as PptxViewer;
			let held: ReturnType<typeof holdPresentationParse> | undefined;
			let loading: Promise<void> | undefined;
			try {
				const { slides } = await seedReader.load(audio.slice().buffer);
				const seed = preparePackageSlides(slides, audio, 1 << 20);
				if (typeof seed === 'string') throw new Error(seed);
				writeSlidesToYDoc(seed, room.doc, factories);
				const media = seed[0]?.elements.find((el) => el.type === 'media');
				if (!media?.mediaPath) throw new Error('Expected embedded audio in the room seed');
				const path = media.mediaPath;
				const roomUpdate = Y.encodeStateAsUpdate(room.doc);
				const join = { ...config(room.session, 'viewer'), packageBackedMedia: true };
				if (previous === 'pending progressive') held = holdPresentationParse(PptxHandler);
				if (long) {
					loading = viewer.loadFile(long);
					await (held?.entered ?? loading);
					expect(onPartialLoad.mock.calls).toEqual([['editable']]);
					expect(viewer.store.get().deckLoading).toBe(Boolean(held));
				}
				const joining = viewer.startCollaboration(join);
				if (held) {
					// A room cannot adopt or broadcast a partial deck while parsing is held.
					expect(viewer.getCollaborationState().active).toBe(false);
					held.release();
					await loading;
				}
				await joining;
				const { deckLoad } = viewer.store.get();
				const deck = () =>
					(
						viewer as unknown as {
							loading: { progressiveDeck(): ProgressiveDeckController | null };
						}
					).loading.progressiveDeck();
				const old = deck();
				await viewer.loadFile(audio);
				// The room's package replaced the long deck: nothing waits for that one any more.
				expect(deck()).toBeNull();
				expect(old?.isWaiting() ?? false).toBe(false);
				const url = viewer.store.get().mediaDataUrls.get(path);
				const stockSource = () =>
					container
						.querySelector(`[data-pptx-viewport] [data-element-id="${media.id}"] audio`)
						?.getAttribute('src');
				await expect.poll(stockSource).toMatch(/^blob:/u);
				expect(stockSource()).toBe(url);
				expect(viewer.getSlides().map((slide) => slide.id)).toEqual(seed.map((slide) => slide.id));
				expect(viewer.store.get()).toMatchObject({ deckLoad, deckLoading: false });
				const before = viewer.store.get();
				const handler = viewer.getHandler();
				await viewer.loadFile(audio.slice());
				expect(viewer.store.get()).toBe(before);
				expect(viewer.getHandler()).toBe(handler);
				expect(stockSource()).toBe(url);
				expect(Y.encodeStateAsUpdate(room.doc)).toEqual(roomUpdate);
			} finally {
				held?.release();
				await loading;
				if (held) vi.restoreAllMocks();
				await vi.dynamicImportSettled();
				viewer.destroy();
				room.doc.destroy();
				seedReader.dispose();
				container.remove();
			}
		},
		60_000,
	);

	it('keeps local sections and custom show selection when reattaching identical package bytes', async () => {
		const room = await restorePackageRoom();
		const container = document.body.appendChild(document.createElement('div'));
		const viewer = createPptxViewer(container, {
			editable: true,
			googleFonts: false,
		}) as PptxViewer;
		try {
			await viewer.loadFile(room.content);
			await viewer.startCollaboration({ ...room.config, role: 'collaborator' });
			const settings = {
				sections: [{ id: 'mine', name: 'Mine', slideIds: [room.slide.id] }],
				customShows: [{ id: '7', name: 'Short', slideRIds: [room.slide.rId] }],
				activeCustomShowId: '7',
			};
			viewer.store.set(settings);
			await viewer.loadFile(new Blob([room.content.slice().buffer]));
			expect(viewer.store.get()).toMatchObject(settings);
		} finally {
			viewer.destroy();
			room.dispose();
			container.remove();
		}
	});

	it('keeps unsaved slide numbering, the live handler and an inline draft on identical attachment', async () => {
		const room = await restorePackageRoom();
		const container = document.body.appendChild(document.createElement('div'));
		const viewer = createPptxViewer(container, {
			editable: true,
			googleFonts: false,
			autosave: false,
		}) as PptxViewer;
		const savedFirstSlideNumber = async () => {
			const handler = new PptxHandler();
			try {
				const bytes = await viewer.save();
				return (await handler.load(bytes.slice().buffer)).firstSlideNumber;
			} finally {
				handler.dispose();
			}
		};
		try {
			const input = room.content.slice().buffer;
			await viewer.loadFile(input);
			new Uint8Array(input).fill(0); // The caller can reuse its buffer after the load.
			await viewer.startCollaboration({ ...room.config, role: 'collaborator' });
			const update = Y.encodeStateAsUpdate(room.doc);
			const { updateFirstSlideNumber } = viewer.editor.getEditActions();
			updateFirstSlideNumber(42);
			expect(await savedFirstSlideNumber()).toBe(42); // control without attachment
			updateFirstSlideNumber(43);
			const text = room.slide.elements.find((element) => element.type === 'text')!;
			container
				.querySelector(`[data-pptx-viewport] [data-element-id="${text.id}"]`)!
				.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
			const surface = container.querySelector<HTMLElement>('[data-inline-editor]')!;
			expect(surface).not.toBeNull();
			surface.focus();
			const before = viewer.store.get();
			const handler = viewer.getHandler();
			await viewer.loadFile(new Blob([room.content.slice().buffer]));
			expect(viewer.store.get().firstSlideNumber).toBe(43);
			expect(viewer.store.get()).toBe(before);
			expect(viewer.getHandler()).toBe(handler);
			expect(container.querySelector('[data-inline-editor]')).toBe(surface);
			expect(document.activeElement).toBe(surface);
			expect(Y.encodeStateAsUpdate(room.doc)).toEqual(update);
			expect(await savedFirstSlideNumber()).toBe(43);
			viewer.setEditable(false);
			await viewer.loadFile(room.content);
			expect(viewer.getMode()).toBe('preview');
		} finally {
			await vi.dynamicImportSettled();
			viewer.destroy();
			room.dispose();
			container.remove();
		}
	});

	it.each(['stop', 'restart', 'join then leave'] as const)(
		'discards a pending host URL across a package room %s',
		async (action) => {
			const room = await restorePackageRoom();
			const container = document.body.appendChild(document.createElement('div'));
			const viewer = createPptxViewer(container, {
				editable: true,
				googleFonts: false,
			}) as PptxViewer;
			const config = { ...room.config, role: 'collaborator' as const };
			let release!: () => void;
			const response = new Promise<Response>((resolve) => {
				release = () => resolve(new Response(room.content.slice().buffer));
			});
			const fetch = vi.fn(() => response);
			vi.stubGlobal('fetch', fetch);
			let pending: Promise<void> | undefined;
			try {
				const joining =
					action === 'join then leave' ? undefined : viewer.startCollaboration(config);
				pending = viewer.loadUrl('https://backing.invalid/deck.pptx');
				expect(fetch).toHaveBeenCalledOnce();
				await (joining ?? viewer.startCollaboration(config));
				if (action === 'restart') await viewer.startCollaboration(config);
				else viewer.stopCollaboration();
				const before = viewer.store.get();
				const update = Y.encodeStateAsUpdate(room.doc);
				release();
				await pending;
				expect(viewer.getHandler()).toBeNull();
				expect(viewer.store.get()).toEqual({ ...before, loading: false });
				expect(Y.encodeStateAsUpdate(room.doc)).toEqual(update);
			} finally {
				viewer.destroy();
				release();
				await pending;
				vi.unstubAllGlobals();
				room.dispose();
				container.remove();
			}
		},
	);

	it('disposes an old backing parse if a different room takes over before media resolves', async () => {
		const fixtures = await presentationLoadFixtures(PptxHandler);
		const first = host(true);
		const second = host(true);
		first.seed('first');
		second.seed('second');
		const container = document.body.appendChild(document.createElement('div'));
		const viewer = createPptxViewer(container, {
			editable: true,
			googleFonts: false,
		}) as PptxViewer;
		const held = holdPresentationAsset(PptxHandler);
		let pending: Promise<void> | undefined;
		try {
			await viewer.startCollaboration({ ...config(first.session), packageBackedMedia: true });
			pending = viewer.loadFile(fixtures.first);
			await held.entered;
			await viewer.startCollaboration({ ...config(second.session), packageBackedMedia: true });
			const before = viewer.store.get();
			held.release();
			await pending;
			expect(held.disposal).toHaveBeenCalledOnce();
			expect(viewer.getHandler()).toBeNull();
			expect(viewer.store.get()).toBe(before);
			expect(viewer.getSlides()[0].id).toBe('second');
		} finally {
			held.release();
			await pending;
			viewer.destroy();
			vi.restoreAllMocks();
			first.doc.destroy();
			second.doc.destroy();
			container.remove();
		}
	});

	it('lets an explicit open replace a room deck and supersede a pending host URL', async () => {
		const room = await restorePackageRoom();
		const other = await editableDeck(3);
		const container = document.body.appendChild(document.createElement('div'));
		const viewer = createPptxViewer(container, {
			editable: true,
			googleFonts: false,
		}) as PptxViewer;
		const originalUpdate = Y.encodeStateAsUpdate(room.doc);
		let release!: () => void;
		const response = new Promise<Response>((resolve) => {
			release = () => resolve(new Response(room.content.slice().buffer));
		});
		vi.stubGlobal(
			'fetch',
			vi.fn(() => response),
		);
		let pending: Promise<void> | undefined;
		try {
			await viewer.startCollaboration({ ...room.config, role: 'collaborator' });
			await viewer.loadFile(room.content);
			viewer.store.set({ sections: [{ id: 'old', name: 'Old', slideIds: [room.slide.id] }] });
			await viewer.loadFile(other);
			expect(viewer.getSlides()).toEqual([room.slide]);
			expect(Y.encodeStateAsUpdate(room.doc)).toEqual(originalUpdate);
			expect(viewer.store.get().sections).toEqual([]);
			pending = viewer.loadUrl('https://backing.invalid/deck.pptx');
			await viewer.openCloudFile({
				entry: { id: 'other', name: 'Other.pptx', type: 'file', kind: 'pptx' },
				kind: 'pptx',
				fileName: 'Other.pptx',
				bytes: other,
				canEdit: true,
				storage: { save: vi.fn() },
			});
			const { deckLoad } = viewer.store.get();
			const handler = viewer.getHandler();
			release();
			await pending;
			expect(viewer.getSlides()).toHaveLength(3);
			expect(readSlidesFromYDoc(room.doc)).toHaveLength(3);
			expect(viewer.store.get()).toMatchObject({ deckLoad, loading: false, error: null });
			expect(viewer.getHandler()).toBe(handler);
			// The identical bytes are still a replacement when explicitly opened, not attached.
			viewer.editor.getEditActions().updateFirstSlideNumber(43);
			await viewer.openCloudFile({
				entry: { id: 'other', name: 'Other.pptx', type: 'file', kind: 'pptx' },
				kind: 'pptx',
				fileName: 'Other.pptx',
				bytes: other,
				canEdit: true,
				storage: { save: vi.fn() },
			});
			expect(viewer.store.get().deckLoad).toBe(deckLoad + 1);
			expect(viewer.store.get().firstSlideNumber).not.toBe(43);
			expect(viewer.getHandler()).not.toBe(handler);
		} finally {
			viewer.destroy();
			release();
			await pending;
			vi.unstubAllGlobals();
			room.dispose();
			container.remove();
		}
	});

	it('waits for host storage before sharing an inserted picture or saving the deck', async () => {
		const room = host(true);
		const container = document.createElement('div');
		document.body.appendChild(container);
		const viewer = createPptxViewer(container, { editable: true });
		const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
		const reopened = new PptxHandler();
		let complete!: (reference: string) => void;
		const storeMedia = vi.fn(
			() =>
				new Promise<string>((resolve) => {
					complete = resolve;
				}),
		);
		const onWriteError = vi.fn();
		const imageData =
			'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz0AAAAASUVORK5CYII=';
		try {
			await viewer.loadFile(await handler.save(data.slides));
			await viewer.startCollaboration({
				...config(room.session),
				hostMedia: { storeMedia, onWriteError },
			});
			await expect.poll(() => readSlidesFromYDoc(room.doc).length).toBe(1);
			(viewer as PptxViewer).editor.getEditActions().insertElement({
				id: 'inserted-picture',
				type: 'image',
				imageData,
				x: 10,
				y: 10,
				width: 100,
				height: 100,
			});
			await vi.waitFor(() => expect(storeMedia).toHaveBeenCalledOnce());
			expect(readSlidesFromYDoc(room.doc)[0].elements).not.toContainEqual(
				expect.objectContaining({ id: 'inserted-picture' }),
			);
			await expect(viewer.getContent()).rejects.toThrow('not been shared');
			complete('stored-picture');
			await expect.poll(() => room.doc.getMap(YDOC_MEDIA_KEY).size).toBe(1);
			const saved = await viewer.getContent();
			const loaded = await reopened.load(Uint8Array.from(saved).buffer, {
				eagerDecodeImages: true,
				preferDataUrls: true,
			});
			expect(loaded.slides[0].elements).toContainEqual(expect.objectContaining({ imageData }));
			expect(onWriteError).not.toHaveBeenCalled();
		} finally {
			viewer.destroy();
			handler.dispose();
			reopened.dispose();
			room.doc.destroy();
			container.remove();
		}
	});

	it('keeps original package media and saves new hosted media in the same borrowed room', async () => {
		const room = await restorePackageRoom();
		const container = document.body.appendChild(document.createElement('div'));
		const viewer = createPptxViewer(container, {
			editable: true,
			googleFonts: false,
		}) as PptxViewer;
		const reopened = new PptxHandler();
		const bytes = Uint8Array.from(atob(pixel.split(',')[1]!), (char) => char.charCodeAt(0));
		let complete!: (reference: string) => void;
		const storeMedia = vi.fn(
			() =>
				new Promise<string>((resolve) => {
					complete = resolve;
				}),
		);
		const onWriteError = vi.fn();
		try {
			const original = Y.encodeStateAsUpdate(room.doc);
			const packagePicture = room.slide.elements.find(({ type }) => type === 'picture');
			expect(packagePicture).toMatchObject({ imagePath: expect.any(String) });
			await viewer.startCollaboration({
				...room.config,
				role: 'collaborator',
				hostMedia: { storeMedia, onWriteError },
			});
			await viewer.loadFile(room.content);
			expect(viewer.getSlides()).toEqual([room.slide]);
			expect(Y.encodeStateAsUpdate(room.doc)).toEqual(original);
			expect(storeMedia).not.toHaveBeenCalled();

			viewer.editor.getEditActions().insertElement({
				id: 'hosted-picture',
				type: 'image',
				imageData: pixel,
				x: 10,
				y: 10,
				width: 100,
				height: 100,
			});
			await vi.waitFor(
				() => expect(storeMedia).toHaveBeenCalledExactlyOnceWith({ bytes, type: 'image/png' }),
				{ timeout: 10_000 },
			);
			expect(Y.encodeStateAsUpdate(room.doc)).toEqual(original);
			await expect(viewer.getContent()).rejects.toThrow('not been shared');
			complete('stored-picture');
			const media = room.doc.getMap(YDOC_MEDIA_KEY);
			await expect.poll(() => media.size).toBe(1);
			expect(Array.from(media.values())).toEqual([
				{ t: 'image/png', r: 'stored-picture', n: bytes.length },
			]);
			const [shared] = readSlidesFromYDoc(room.doc);
			expect(shared.backgroundImagePath).toBe(room.slide.backgroundImagePath);
			expect(shared.elements.find(({ id }) => id === packagePicture?.id)).toEqual(packagePicture);

			// Who changed the slide is noted after the change itself, once that code has loaded.
			await expect.poll(() => room.doc.getMap('pptx:changes').size, { timeout: 10_000 }).toBe(1);
			const published = Y.encodeStateAsUpdate(room.doc);
			const saved = await viewer.getContent();
			expect(Y.encodeStateAsUpdate(room.doc)).toEqual(published);
			const loaded = await reopened.load(Uint8Array.from(saved).buffer, {
				eagerDecodeImages: true,
				preferDataUrls: true,
			});
			expect(loaded.slides).toHaveLength(1);
			expect(loaded.slides[0].backgroundImage).toBe(pixel);
			expect(loaded.slides[0].elements).toEqual(
				expect.arrayContaining(
					[otherPixel, pixel].map((imageData) => expect.objectContaining({ imageData })),
				),
			);
			expect(storeMedia).toHaveBeenCalledOnce();
			expect(onWriteError).not.toHaveBeenCalled();
		} finally {
			viewer.destroy();
			reopened.dispose();
			room.dispose();
			container.remove();
		}
	});

	it('keeps the public viewer read-only through file loading and mode changes', async () => {
		const room = host(true);
		const container = document.createElement('div');
		document.body.appendChild(container);
		const viewer = createPptxViewer(container, { editable: true });
		const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
		try {
			await viewer.startCollaboration(config(room.session, 'viewer'));
			await viewer.loadFile(await handler.save(data.slides));
			viewer.setEditable(true);
			viewer.setMode('edit');
			expect(viewer.getMode()).toBe('preview');
			expect(container.querySelector('.pptxv-editable')).toBeNull();
			viewer.stopCollaboration();
			expect(viewer.getMode()).toBe('edit');
		} finally {
			viewer.destroy();
			handler.dispose();
			container.remove();
		}
	}, 15000);

	it('publishes a late bootstrap into an empty creator room without discarding it', async () => {
		const room = host(true);
		const { collab, store } = build();
		store.set({ slides: [] });
		await collab.start({ ...config(room.session), sessionIntent: 'create' });
		collab.beginContentLoad('bootstrap');
		store.set({ slides: [slide('parsed-bootstrap')] });
		collab.notifyContentLoaded('bootstrap');
		expect(store.get().slides[0].id).toBe('parsed-bootstrap');
		expect(readSlidesFromYDoc(room.doc)[0].id).toBe('parsed-bootstrap');
		room.update({ status: 'connected', synced: false });
		reconcileSlidesInYDoc([], room.doc, factories, 'host');
		room.update({ status: 'connected', synced: true });
		expect(store.get().slides).toStrictEqual([]);
		collab.destroy();
	});

	it('does not persist an in-flight save after readiness closes and reopens', async () => {
		vi.useFakeTimers();
		const room = host(true);
		room.seed('remote');
		const store = createStore(createInitialViewerState());
		let finish!: (bytes: Uint8Array) => void;
		const save = vi.fn(
			() =>
				new Promise<Uint8Array>((resolve) => {
					finish = resolve;
				}),
		);
		const onWriteBack = vi.fn();
		const collab = createCollaborationController({
			store,
			getHandler: () => ({ save }) as unknown as PptxHandler,
			setEditable: vi.fn(),
		});
		await collab.start({ ...config(room.session, 'owner'), onWriteBack, writeBackDebounceMs: 0 });
		store.set({ slides: [slide('edited')] });
		await vi.advanceTimersByTimeAsync(0);
		expect(save).toHaveBeenCalledOnce();
		room.update({ status: 'connected', synced: false });
		room.update({ status: 'connected', synced: true });
		finish(new Uint8Array([1]));
		await vi.advanceTimersByTimeAsync(0);
		expect(onWriteBack).not.toHaveBeenCalled();
		collab.destroy();
	});

	it('adopts an emptied established room before reopening a paused gate', async () => {
		const room = host(true);
		room.seed('remote');
		const { collab, store } = build();
		await collab.start(config(room.session));
		room.update({ status: 'disconnected', synced: false });
		reconcileSlidesInYDoc([], room.doc, factories, 'host');
		store.set({ slides: [slide('stale-local')] });
		room.update({ status: 'connected', synced: true });
		expect(store.get().slides).toStrictEqual([]);
		expect(readSlidesFromYDoc(room.doc)).toStrictEqual([]);
		collab.destroy();
	});

	it('keeps an empty joined room unseeded until an explicit user load', async () => {
		const room = host(true);
		const { collab, store } = build();
		await collab.start({ ...config(room.session), sessionIntent: 'join' });
		collab.beginContentLoad('bootstrap');
		store.set({ slides: [slide('placeholder')] });
		collab.notifyContentLoaded('bootstrap');
		expect(readSlidesFromYDoc(room.doc)).toStrictEqual([]);
		expect(collab.livePatcher.isActive()).toBeFalsy();
		collab.beginContentLoad('user');
		store.set({ slides: [slide('opened-file')] });
		collab.notifyContentLoaded('user');
		expect(readSlidesFromYDoc(room.doc)[0].id).toBe('opened-file');
		expect(collab.livePatcher.isActive()).toBeTruthy();
		collab.destroy();
	});

	it('releases the join barrier on adoption and permits later empty and new decks', async () => {
		const room = host(true);
		const { collab, store } = build();
		await collab.start({ ...config(room.session), sessionIntent: 'join' });
		room.seed('remote');
		expect(collab.livePatcher.isActive()).toBeTruthy();
		store.set({ slides: [] });
		expect(readSlidesFromYDoc(room.doc)).toStrictEqual([]);
		store.set({ slides: [slide('new-slide')] });
		expect(readSlidesFromYDoc(room.doc)[0].id).toBe('new-slide');
		reconcileSlidesInYDoc([], room.doc, factories, 'host');
		expect(store.get().slides).toStrictEqual([]);
		collab.destroy();
	});

	it('reports joining a host room as a deck load, and a peer edit as an edit', async () => {
		const room = host(true);
		const { collab, store } = build();
		await collab.start({ ...config(room.session), sessionIntent: 'join' });
		expect(store.get().deckLoad).toBe(0);
		room.seed('remote');
		expect(store.get().slides[0].id).toBe('remote');
		expect(store.get().deckLoad).toBe(1);
		room.seed('peer-edit');
		expect(store.get().slides[0].id).toBe('peer-edit');
		expect(store.get().deckLoad).toBe(1);
		collab.destroy();
	});

	it('adopts an already-synced document before enabling writes and borrows ownership', async () => {
		const room = host(true);
		room.seed('remote');
		const { collab, store } = build();
		const unsubscribe = store.subscribe((state, previous) => {
			if (state.slides !== previous.slides) {
				expect(collab.livePatcher.isActive()).toBeFalsy();
			}
		});
		await collab.start(config(room.session));
		unsubscribe();
		expect(store.get().slides[0].id).toBe('remote');
		expect(readSlidesFromYDoc(room.doc)[0].id).toBe('remote');
		expect(collab.livePatcher.isActive()).toBeTruthy();
		expect(createCollabProvider).not.toHaveBeenCalled();
		room.awareness.setLocalStateField('hostField', 'updated');
		collab.destroy();
		expect(room.destroy).not.toHaveBeenCalled();
		expect(room.awareness.destroy).not.toHaveBeenCalled();
		expect(room.awareness.getLocalState()).toStrictEqual({
			hostField: 'updated',
			presence: { userName: 'Host' },
		});
		expect(room.unsubscribe).toHaveBeenCalledOnce();
		expect([...room.events.values()].every((listeners) => listeners.size === 0)).toBeTruthy();
	});

	it('never opens a grace gate and adopts a delayed room before publishing', async () => {
		vi.useFakeTimers();
		const room = host();
		const { collab, store } = build();
		await collab.start(config(room.session));
		store.set({ slides: [slide('unsynced-local')] });
		await vi.advanceTimersByTimeAsync(120_000);
		expect(readSlidesFromYDoc(room.doc)).toStrictEqual([]);
		expect(collab.livePatcher.isActive()).toBeFalsy();
		room.seed('remote');
		room.update({ status: 'connected', synced: true });
		expect(store.get().slides[0].id).toBe('remote');
		expect(readSlidesFromYDoc(room.doc)[0].id).toBe('remote');
		store.set({ slides: [slide('edited')] });
		expect(readSlidesFromYDoc(room.doc)[0].id).toBe('edited');
		collab.destroy();
	});

	it('uses synced independently of status and detaches a replaced session', async () => {
		const first = host(true);
		const second = host(true);
		second.seed('second');
		const { collab, store } = build();
		await collab.start(config(first.session));
		first.update({ status: 'disconnected', synced: true });
		expect(collab.getStatus()).toBe('disconnected');
		store.set({ slides: [slide('offline')] });
		expect(readSlidesFromYDoc(first.doc)[0].id).toBe('offline');
		first.update({ status: 'connected', synced: false });
		expect(collab.livePatcher.isActive()).toBeFalsy();
		await collab.start(config(second.session));
		first.seed('old-room');
		first.update({ status: 'error', synced: true });
		expect(store.get().slides[0].id).toBe('second');
		expect(collab.getStatus()).toBe('connecting');
		expect(first.unsubscribe).toHaveBeenCalledOnce();
		collab.destroy();
	});

	it('keeps viewer role read-only including the live patch channel and restores editing', async () => {
		const room = host(true);
		room.seed('remote');
		const { collab, store } = build();
		await collab.start(config(room.session, 'viewer'));
		expect(store.get().editable).toBeFalsy();
		store.set({ slides: [slide('local')] });
		expect(collab.livePatcher.isActive()).toBeFalsy();
		expect(readSlidesFromYDoc(room.doc)[0].id).toBe('remote');
		collab.destroy();
		expect(store.get().editable).toBeTruthy();
	});

	it('does not attach an external session after a pending start is cancelled', async () => {
		const room = host(true);
		const { collab } = build();
		const pending = collab.start(config(room.session));
		collab.stop();
		await pending;
		expect(collab.isActive()).toBeFalsy();
		expect(room.destroy).not.toHaveBeenCalled();
		expect(room.awareness.getLocalState()?.presence).toStrictEqual({ userName: 'Host' });
		collab.destroy();
	});
});

describe('viewer-owned Vanilla collaboration', () => {
	function hostSession(hub: ReturnType<typeof createMemoryHub>, roomId: string) {
		return createCollabSession({
			roomId,
			provider: transportProvider({ transport: hub.createTransport(roomId) }),
			user: { name: 'Host' },
			heartbeatMs: 0,
		});
	}

	it('joins the provider room, converges on its deck and destroys the session on stop', async () => {
		const hub = createMemoryHub();
		const peer = hostSession(hub, 'owned-room');
		reconcileSlidesInYDoc([slide('remote')], peer.doc, factories, 'host');
		const { collab, store } = build();
		const input = resolveCollaborationConfig({
			roomId: 'owned-room',
			provider: transportProvider({ transport: hub.createTransport('owned-room') }),
			user: { name: 'Ada' },
			intent: 'join',
		})!;
		const pending = collab.start(input);
		expect(collab.getStatus()).toBe('connecting');
		await pending;
		expect(collab.isActive()).toBeTruthy();
		await vi.waitFor(() =>
			expect(store.get().slides.map((item) => item.id)).toStrictEqual(['remote']),
		);
		expect(collab.getState()).toMatchObject({ active: true, roomId: 'owned-room' });
		expect(peer.peers()).toHaveLength(1);
		collab.stop();
		expect(collab.isActive()).toBeFalsy();
		expect(peer.peers()).toHaveLength(0);
		expect(peer.doc.isDestroyed).toBeFalsy();
		collab.destroy();
		peer.destroy();
	});

	it('shares between windows without a server and opens nothing when stopped while pending', async () => {
		const input = resolveCollaborationConfig({ roomId: 'tabs', user: { name: 'Tab' } })!;
		const { collab } = build();
		await collab.start(input);
		expect(collab.isActive()).toBeTruthy();
		expect(collab.getStatus()).toBe('connected');
		const pending = collab.start(input);
		collab.stop();
		await pending;
		expect(collab.isActive()).toBeFalsy();
		expect(collab.getStatus()).toBe('disconnected');
		collab.destroy();
	});

	it('reports an invalid provider room as an error', async () => {
		const { collab } = build();
		await collab.start(resolveCollaborationConfig({ roomId: '', provider: (() => {}) as never })!);
		expect(collab.getStatus()).toBe('error');
		collab.destroy();
	});
});
