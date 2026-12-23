// @vitest-environment happy-dom
/** Edits that had not reached the room, or a screen that had not shown it, when it changed. */
import type {
	CollaborationConfig,
	DeckStyleHost,
	HeldDeck,
	YDocLike,
	YjsFactories,
} from 'ooxml-ui/pptx';
import {
	readCollaborationSlidesForSave,
	readSlidesFromYDoc,
	reconcileSlidesInYDoc,
} from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import React, { act, useMemo, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { useDeckStyleHost } from '../useDeckStyleHost';
import { useRoomSlidesSetter } from './show-room-slides';
import { useYjsDocumentSync } from './useYjsDocumentSync';

const slide = (id: string, notes?: string): PptxSlide =>
	({ id, rId: id, slideNumber: 1, elements: [], ...(notes ? { notes } : {}) }) as PptxSlide;
const factories: YjsFactories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
};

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

let design: DeckStyleHost;
let root: Root;
let doc: Y.Doc;
let slides: PptxSlide[];
let setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
let paused = false;
let loadVersion = 0;
let hostMedia: CollaborationConfig['hostMedia'];

const room = (): PptxSlide[] => readSlidesFromYDoc(doc as unknown as YDocLike);
const peerWrites = (...next: PptxSlide[]): void =>
	reconcileSlidesInYDoc(next, doc as unknown as YDocLike, factories, 'peer');

function Probe({ connected, hosted }: { connected: boolean; hosted: boolean }): null {
	[slides, setSlides] = useState([slide('s1'), slide('s2'), slide('s3')]);
	const config = useMemo(
		() =>
			hosted
				? ({
						externalSession: {
							doc,
							getSnapshot: () => ({ status: 'connected', synced: true }),
							subscribe: () => () => {},
						},
						hostMedia,
					} as unknown as CollaborationConfig)
				: undefined,
		[hosted],
	);
	const heldDeckRef = useRef<HeldDeck | undefined>(undefined);
	const handlerRef = useRef(handler as never);
	design = useDeckStyleHost({
		slides,
		setSlides,
		templateElementsBySlideId: {},
		setTemplateElementsBySlideId: () => {},
		theme: undefined,
		setTheme: () => {},
		themeColorMap: undefined,
		handlerRef,
		heldDeckRef,
		selectedSlideIds: [],
		holdTracking: () => {},
		bumpHistory: () => {},
		markDirty: () => {},
	});
	useYjsDocumentSync({
		doc,
		slides: design.held()?.slides ?? slides,
		setSlides: useRoomSlidesSetter(setSlides, heldDeckRef),
		isConnected: connected,
		isSynced: connected,
		config,
		templateElementsBySlideId: {},
		isPaused: () => paused || heldDeckRef.current !== undefined,
		loadVersion,
	});
	return null;
}

async function render(connected = true, hosted = false): Promise<void> {
	await act(async () => {
		root.render(<Probe connected={connected} hosted={hosted} />);
	});
	await act(async () => {
		await new Promise((resolve) => {
			setTimeout(resolve, 20);
		});
	});
}

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	root = createRoot(document.createElement('div'));
	doc = new Y.Doc();
	paused = false;
	loadVersion = 0;
	hostMedia = undefined;
});
afterEach(() => {
	act(() => root.unmount());
	doc.destroy();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
});

describe.each([
	['the built-in sync', false],
	['a host session', true],
])('a collaborator changes the room through %s', (_name, hosted) => {
	it('keeps an edit that is not rendered or published yet', async () => {
		await render(true, hosted);
		await act(async () => {
			setSlides((current) => [slide('s1', 'mine'), ...current.slice(1)]);
			peerWrites(slide('s1'), slide('s2', 'theirs'));
		});
		await render(true, hosted);
		const expected = [slide('s1', 'mine'), slide('s2', 'theirs')];
		expect(slides).toStrictEqual(expected);
		expect(room()).toStrictEqual(expected);
	});

	it('has shown the change before the next click can compute an edit from the slides', async () => {
		await render(true, hosted);
		await act(async () => {
			peerWrites(slide('s1'), slide('s2', 'theirs'));
			// What a click handler does that takes the slides of the last render.
			setSlides([slide('s1', 'mine'), ...slides.slice(1)]);
		});
		await render(true, hosted);
		const expected = [slide('s1', 'mine'), slide('s2', 'theirs')];
		expect(slides).toStrictEqual(expected);
		expect(room()).toStrictEqual(expected);
	});

	it('shares a file opened during the session instead of mixing it with the room', async () => {
		await render(true, hosted);
		loadVersion = 1;
		await act(async () => setSlides([slide('new1'), slide('new2')]));
		await render(true, hosted);
		expect(room()).toStrictEqual([slide('new1'), slide('new2')]);
		await act(async () => peerWrites(slide('new1', 'theirs'), slide('new2')));
		await render(true, hosted);
		expect(slides).toStrictEqual([slide('new1', 'theirs'), slide('new2')]);
	});

	it('keeps a collaborator from being reverted by a preview of the same field', async () => {
		await render(true, hosted);
		await act(async () => setSlides(filled('red')));
		await render(true, hosted);
		await act(async () => design.preview(hover));
		expect(slides[0]!.backgroundColor).toBe('blue');
		await act(async () => peerWrites(...filled('green', 'theirs')));
		await render(true, hosted);
		expect(slides[0]).toMatchObject({ backgroundColor: 'blue', notes: 'theirs' });
		expect(room()).toMatchObject(filled('green', 'theirs'));
		await act(async () => design.endPreview());
		await render(true, hosted);
		expect(slides).toMatchObject(filled('green', 'theirs'));
		expect(room()).toMatchObject(filled('green', 'theirs'));
	});

	it('publishes an edit kept behind a preview once the preview ends', async () => {
		await render(true, hosted);
		await act(async () => setSlides(filled('red')));
		await render(true, hosted);
		paused = true; // so that the edit is not sent yet
		await act(async () => {
			setSlides((current) => current.map((item) => ({ ...item, name: 'mine' }) as PptxSlide));
		});
		await act(async () => design.preview(hover));
		paused = false;
		await act(async () => peerWrites(...filled('green')));
		await render(true, hosted);
		await act(async () => design.endPreview());
		await render(true, hosted);
		const expected = [{ ...filled('green')[0]!, name: 'mine' }];
		expect(slides).toMatchObject(expected);
		expect(room()).toMatchObject(expected);
	});

	it('never sends a Design gallery preview', async () => {
		await render(true, hosted);
		const deck = slides;
		paused = true;
		await act(async () => setSlides(deck.map((item) => ({ ...item, notes: 'preview' }))));
		await render(true, hosted);
		expect(room()).toStrictEqual([slide('s1'), slide('s2'), slide('s3')]);
	});
});

it('keeps a picture that is still uploading when a collaborator changes the room', async () => {
	let finish!: (reference: string) => void;
	const storeMedia = vi.fn(() => new Promise<string>((resolve) => (finish = resolve)));
	hostMedia = { storeMedia, onWriteError: vi.fn() };
	await render(true, true);
	const elements = [{ id: 'picture', type: 'picture', imageData: 'data:image/png;base64,AQID' }];
	await act(async () => {
		setSlides((current) => [
			{ ...current[0]!, elements } as unknown as PptxSlide,
			...current.slice(1),
		]);
	});
	await vi.waitFor(() => expect(storeMedia).toHaveBeenCalledOnce());
	await act(async () => peerWrites(slide('s1'), slide('s2', 'theirs')));
	await render(true, true);
	expect(slides).toMatchObject([
		{ id: 's1', elements },
		{ id: 's2', notes: 'theirs' },
	]);
	expect(room()).toStrictEqual([slide('s1'), slide('s2', 'theirs')]);
	await act(async () => finish('stored'));
	await vi.waitFor(() => expect(room()[0]!.elements).toMatchObject([{ id: 'picture' }]));
	expect(room()[1]!.notes).toBe('theirs');
	expect(storeMedia).toHaveBeenCalledOnce();
	expect(hostMedia.onWriteError).not.toHaveBeenCalled();
});

it('can be saved again once a collaborator deleted the slide of an uploading picture', async () => {
	const storeMedia = vi.fn(() => new Promise<string>(() => {}));
	hostMedia = { storeMedia, onWriteError: vi.fn() };
	await render(true, true);
	const save = () => readCollaborationSlidesForSave(doc as unknown as YDocLike);
	const elements = [{ id: 'picture', type: 'picture', imageData: 'data:image/png;base64,AQID' }];
	await act(async () => {
		setSlides((current) => [
			{ ...current[0]!, elements } as unknown as PptxSlide,
			...current.slice(1),
		]);
	});
	await vi.waitFor(() => expect(storeMedia).toHaveBeenCalledOnce());
	expect(save).toThrow('not been shared');
	await act(async () => peerWrites(slide('s2'), slide('s3')));
	await render(true, true);
	expect(slides).toStrictEqual([slide('s2'), slide('s3')]);
	expect(save).not.toThrow();
});

it('keeps an edit made while disconnected when the room changed meanwhile', async () => {
	await render();
	await render(false);
	await act(async () => setSlides([slide('s1', 'mine'), slide('s2'), slide('s3')]));
	peerWrites(slide('s1'), slide('s2', 'theirs'));
	await render();
	const expected = [slide('s1', 'mine'), slide('s2', 'theirs')];
	expect(slides).toStrictEqual(expected);
	expect(room()).toStrictEqual(expected);
});
