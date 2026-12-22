// @vitest-environment happy-dom
import { PptxHandler } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, expect, it, vi } from 'vitest';

import { settlePresentationLoad } from '../../../shared/test-utils/presentation-load.mjs';
import {
	holdPresentationParse,
	longPresentation,
	LONG_DECK,
} from '../../../shared/test-utils/progressive-load.mjs';
import { PowerPointViewer } from './PowerPointViewer';
import type { PowerPointViewerHandle } from './types';

afterEach(() => vi.restoreAllMocks());

/** What waits for the deck runs once React has committed it: an `act` that awaits it never ends. */
async function settled<T>(work: Promise<T>): Promise<T> {
	let done = false;
	const finished = work.finally(() => (done = true));
	finished.catch(() => undefined);
	while (!done) {
		await act(settlePresentationLoad);
	}
	return finished;
}

async function openLongDeck(
	props: {
		onLoad?: () => void;
		onPartialLoad?: (state: 'editable' | 'incomplete') => void;
		onError?: (message: string) => void;
	} = {},
) {
	const content = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const viewer = React.createRef<PowerPointViewerHandle>();
	const host = document.createElement('div');
	document.body.append(host);
	const root = createRoot(host);
	await act(async () => {
		root.render(
			<PowerPointViewer
				ref={viewer}
				content={content}
				canEdit
				autosave={false}
				googleFonts={false}
				{...props}
			/>,
		);
	});
	await act(async () => {
		await held.entered;
		await settlePresentationLoad();
	});
	return {
		held,
		host,
		letGo: async () => {
			await act(async () => {
				root.render(
					<PowerPointViewer
						ref={viewer}
						content={null as unknown as Uint8Array}
						canEdit
						autosave={false}
						googleFonts={false}
						{...props}
					/>,
				);
			});
		},
		// Read again for each call: every render publishes a new handle.
		viewer: () => viewer.current!,
		close: async () => {
			await act(async () => root.unmount());
			host.remove();
		},
	};
}

it('edits a parsed slide while the rest parses, and saves the whole deck', async () => {
	const onLoad = vi.fn();
	const { held, viewer, close } = await openLongDeck({ onLoad });
	try {
		expect(viewer().getSlideCount()).toBe(LONG_DECK);
		expect(onLoad).not.toHaveBeenCalled();
		const id = viewer().getElements(0).at(-1)!.id;
		await act(async () => viewer().updateElement(id, { x: 123 }));
		let bytes: Uint8Array | undefined;
		const saved = viewer()
			.getContent()
			.then((result) => (bytes = result));
		await act(settlePresentationLoad);
		expect(bytes).toBeUndefined();
		held.release();
		await settled(saved);
		expect(onLoad).toHaveBeenCalledOnce();
		const reader = new PptxHandler();
		const written = await reader.load(Uint8Array.from(bytes!).buffer);
		expect(written.slides).toHaveLength(LONG_DECK);
		expect(written.slides[0]!.elements.at(-1)).toMatchObject({ text: 'Slide 1', x: 123 });
		expect(written.slides.at(-1)!.elements.at(-1)).toMatchObject({ text: `Slide ${LONG_DECK}` });
		reader.dispose();
		await act(async () => viewer().undo());
		expect(viewer().getElements(0).at(-1)!.x).not.toBe(123);
		expect(viewer().getElements(LONG_DECK - 1)).not.toHaveLength(0);
	} finally {
		held.release();
		await close();
	}
}, 30_000);

it('keeps an edited deck when the load fails, and saves nothing', async () => {
	vi.spyOn(console, 'error').mockImplementation(() => undefined);
	const onError = vi.fn();
	const onPartialLoad = vi.fn();
	const { held, host, viewer, close } = await openLongDeck({ onError, onPartialLoad });
	try {
		expect(onPartialLoad.mock.calls).toEqual([['editable']]);
		const id = viewer().getElements(0).at(-1)!.id;
		const { x } = viewer().getElements(0).at(-1)!;
		await act(async () => viewer().updateElement(id, { x: 123 }));
		await act(async () => {
			held.fail();
			await settlePresentationLoad();
		});
		expect(viewer().getSlideCount()).toBe(LONG_DECK);
		expect(viewer().getElements(0).at(-1)!.x).toBe(123);
		expect(viewer().isDirty()).toBe(true);
		expect(onPartialLoad.mock.calls).toEqual([['editable'], ['incomplete']]);
		expect(onError).toHaveBeenCalledExactlyOnceWith(expect.stringMatching(/./u));
		await expect(viewer().getContent()).rejects.toThrow(/did not finish/u);
		expect(host.querySelector('[data-pptx-deck-incomplete] button')).not.toBeNull();
		await act(async () => viewer().undo());
		expect(viewer().getElements(0).at(-1)!.x).toBe(x);
	} finally {
		await close();
	}
}, 30_000);

it('finishes a deck whose bytes the host lets go of while it loads', async () => {
	const { held, viewer, letGo, close } = await openLongDeck();
	try {
		const id = viewer().getElements(0).at(-1)!.id;
		await act(async () => viewer().updateElement(id, { x: 123 }));
		await letGo();
		held.release();
		const bytes = await settled(viewer().getContent());
		expect(bytes.byteLength).toBeGreaterThan(0);
		expect(viewer().getElements(LONG_DECK - 1)).not.toHaveLength(0);
	} finally {
		held.release();
		await close();
	}
}, 30_000);

it('leaves only the error when the load fails and nobody has touched the deck', async () => {
	vi.spyOn(console, 'error').mockImplementation(() => undefined);
	const { held, viewer, close } = await openLongDeck();
	try {
		await act(async () => {
			held.fail();
			await settlePresentationLoad();
		});
		expect(viewer().getSlideCount()).toBe(0);
		expect(viewer().isDirty()).toBe(false);
		expect(viewer().canUndo()).toBe(false);
	} finally {
		await close();
	}
}, 30_000);
