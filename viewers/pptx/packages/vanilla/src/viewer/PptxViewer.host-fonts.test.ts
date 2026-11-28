// @vitest-own-worker: mounts a full viewer.
/**
 * The `fonts` option through the vanilla viewer's host-fonts controller (`./host-fonts`): the
 * faces join the document's `FontFaceSet` before a deck is shown, `setFonts` swaps them (the
 * replaced ones are deleted), `destroy()` removes the rest, the font picker state gets the
 * families, and no `<style data-pptx-user-fonts>` is injected any more.
 */
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { createViewerBuildingBlocks } from '../building-blocks/create-viewer-building-blocks';
import { createPptxViewer } from './PptxViewer';
import type { PptxViewer } from './PptxViewer';

/** Each face's `load()` waits for {@link releaseFaces}, so a test can hold fonts back. */
let gate: Promise<void> = Promise.resolve();
let releaseFaces: () => void = () => {};

class StubFontFace {
	status = 'unloaded';
	constructor(
		readonly family: string,
		readonly source: unknown,
	) {}
	async load(): Promise<this> {
		await gate;
		this.status = 'loaded';
		return this;
	}
}

class StubFontFaceSet extends EventTarget {
	readonly faces = new Set<StubFontFace>();
	readonly add = vi.fn((face: StubFontFace) => {
		this.faces.add(face);
		return this;
	});
	readonly delete = vi.fn((face: StubFontFace) => this.faces.delete(face));
	has(face: StubFontFace): boolean {
		return this.faces.has(face);
	}
	forEach(callback: (face: StubFontFace) => void): void {
		this.faces.forEach((face) => callback(face));
	}
	families(): string[] {
		return [...this.faces].map((face) => face.family);
	}
}

const original = Object.getOwnPropertyDescriptor(document, 'fonts');
let fontSet: StubFontFaceSet;

beforeEach(() => {
	gate = Promise.resolve();
	fontSet = new StubFontFaceSet();
	vi.stubGlobal('FontFace', StubFontFace);
	Object.defineProperty(document, 'fonts', { configurable: true, value: fontSet });
});

afterEach(() => {
	vi.unstubAllGlobals();
	if (original) {
		Object.defineProperty(document, 'fonts', original);
	} else {
		delete (document as { fonts?: unknown }).fonts;
	}
	document.body.replaceChildren();
});

const bytes = (seed: number) => new Uint8Array([0, 1, 0, 0, seed]);

function mount(options: Parameters<typeof createPptxViewer>[1]): PptxViewer {
	const container = document.createElement('div');
	document.body.append(container);
	return createPptxViewer(container, options) as PptxViewer;
}

async function blankDeck(): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ title: 'Deck', initialSlideCount: 1 });
	const saved = await handler.save(data.slides);
	handler.dispose();
	return saved;
}

describe('vanilla viewer host fonts', () => {
	it('registers byte and URL entries and offers their families', async () => {
		const fonts = [
			{ family: 'Brand Sans', data: bytes(1) },
			{ family: 'Brand Serif', src: 'data:font/ttf;base64,AAEAAA==', format: 'truetype' as const },
		];
		const viewer = mount({ fonts });
		try {
			// An equal list changes nothing and resolves with the registration in flight.
			await viewer.setFonts([...fonts]);
			expect(fontSet.families()).toEqual(['Brand Sans', 'Brand Serif']);
			expect(fontSet.add).toHaveBeenCalledTimes(2);
			expect(viewer.store.get().hostFontFamilies).toEqual(['Brand Sans', 'Brand Serif']);
			expect(document.querySelector('style[data-pptx-user-fonts]')).toBeNull();
		} finally {
			viewer.destroy();
		}
		expect(fontSet.families()).toEqual([]);
	});

	it('swaps the faces on setFonts and removes the rest on destroy', async () => {
		const keep = { family: 'Keep', data: bytes(2) };
		const drop = { family: 'Drop', data: bytes(3) };
		const viewer = mount({ fonts: [keep, drop] });
		await viewer.setFonts([keep, drop]);
		const dropped = [...fontSet.faces].find((face) => face.family === 'Drop');
		await viewer.setFonts([keep]);
		expect(fontSet.delete).toHaveBeenCalledWith(dropped);
		expect(fontSet.families()).toEqual(['Keep']);
		expect(viewer.store.get().hostFontFamilies).toEqual(['Keep']);
		viewer.destroy();
		expect(fontSet.families()).toEqual([]);
	});

	it('shows the first deck only once the host faces are registered', async () => {
		gate = new Promise<void>((resolve) => {
			releaseFaces = resolve;
		});
		const source = await blankDeck();
		const registeredWhenShown: string[][] = [];
		const viewer = mount({ source, fonts: [{ family: 'Host Face', data: bytes(4) }] });
		const unsubscribe = viewer.store.subscribe((state, previous) => {
			if (state.slides.length > 0 && previous.slides.length === 0) {
				registeredWhenShown.push(fontSet.families());
			}
		});
		// Well past the parse of a one-slide deck, inside the load's 3 s bound for host fonts.
		setTimeout(() => releaseFaces(), 1500);
		try {
			await vi.waitFor(() => expect(viewer.getSlideCount()).toBe(1), { timeout: 10000 });
			expect(registeredWhenShown[0]).toEqual(['Host Face']);
		} finally {
			unsubscribe();
			viewer.destroy();
		}
	}, 20000);
});

describe('vanilla building blocks fonts option', () => {
	it('registers the initial fonts and applies a change live', async () => {
		const first = [{ family: 'Block One', data: bytes(5) }];
		const blocks = createViewerBuildingBlocks({ fonts: first });
		const canvas = document.createElement('div');
		document.body.append(canvas);
		blocks.mountCanvas(canvas);
		const viewer = blocks.viewer!;
		await viewer.setFonts(first);
		expect(fontSet.families()).toEqual(['Block One']);

		const setFonts = vi.spyOn(viewer, 'setFonts');
		blocks.update({ fonts: [{ family: 'Block Two', data: bytes(6) }] });
		expect(setFonts).toHaveBeenCalledOnce();
		await setFonts.mock.results[0]!.value;
		expect(fontSet.families()).toEqual(['Block Two']);
		blocks.destroy();
		expect(fontSet.families()).toEqual([]);
		vi.restoreAllMocks();
	}, 20000);
});
