import type { PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import type { PptxAiBridge } from '../ai/bridge';
import { createPptxAiBridge, type PptxAiBridgePort } from '../ai/bridge-factory';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { configureViewerCollaborationMedia } from './collaboration-slide-publisher';
import { readSlidesFromYDoc } from './collaboration-sync';
import { editHostSlides, hostSlide, hostSlides } from './host-slides';
import { gateHostAiBridge } from './viewer-host-controls';

const path = (index: number) => `ppt/slideLayouts/slideLayout${index}.xml`;
const untold = (index: number) => `room-layout:0a1b2c3d~:${path(index)}`;
const onItsWay = `room-layout:0a1b2c3d:${path(4)}`;
const slide = (id: string, layoutPath?: string): PptxSlide => ({
	id,
	rId: id,
	slideNumber: 1,
	elements: [],
	...(layoutPath && { layoutPath }),
});
const pathsOf = (slides: readonly PptxSlide[]) => slides.map(({ layoutPath }) => layoutPath);

describe('the slides a host gets', () => {
	it('are the own ones while none of them stands on an untold layout', () => {
		const slides = [slide('a', path(1)), slide('b'), slide('c', onItsWay)];
		expect(hostSlides(slides)).toBe(slides);
		expect(hostSlide(slides[0])).toBe(slides[0]);
		expect(hostSlide(undefined)).toBeUndefined();
	});

	it('have the path of the layout that is shown, and stay the same objects', () => {
		const slides = [slide('a', untold(7)), slide('b', path(1))];
		const shown = hostSlides(slides);
		expect(shown).toStrictEqual([slide('a', path(7)), slides[1]]);
		expect(hostSlides(slides)).toBe(shown);
		expect(hostSlide(slides[0])).toBe(shown[0]);
		expect(shown[0]!.elements).toBe(slides[0]!.elements);
		// A state that is changed in place is not answered from before.
		slides[0]!.notes = 'New';
		expect(hostSlides(slides)[0]).toStrictEqual({ ...slide('a', path(7)), notes: 'New' });
	});
});

describe('an edit of a host', () => {
	it('puts the names back on kept slides and copies, and keeps a layout it chose', () => {
		const slides = [slide('a', untold(7)), slide('b', path(7)), slide('c', untold(2))];
		const next = editHostSlides(slides, (shown) => {
			expect(pathsOf(shown)).toStrictEqual([path(7), path(7), path(2)]);
			shown[0]!.notes = 'Edited in place';
			return [
				...shown.slice(0, 2),
				{ ...shown[0]!, id: 'copy' },
				{ ...shown[2]!, layoutPath: path(5) },
			];
		});
		expect(pathsOf(next)).toStrictEqual([untold(7), path(7), untold(7), path(5)]);
		expect(next[0]!.notes).toBe('Edited in place');
	});
});

/** A page with the open deck `slides`, and the bridge its host gets. */
function page(slides: PptxSlide[]) {
	const state = { slides };
	const bridge = createPptxAiBridge({
		getSlides: () => state.slides,
		getCanvasSize: () => ({ width: 960, height: 540 }),
		updateSlides: (update) => (state.slides = update(state.slides)),
		...Object.fromEntries(
			[
				'getTheme',
				'getSections',
				'getPresentationProperties',
				'getCustomProperties',
				'getCoreProperties',
				'getAppProperties',
				'getViewProperties',
				'getTableStyleMap',
				'getTableStylesDefaultId',
				'getTagCollections',
				'setSections',
				'setPresentationProperties',
				'setTagCollections',
				'setDocumentProperties',
			].map((name) => [name, () => undefined]),
		),
	} as unknown as PptxAiBridgePort);
	return { state, host: gateHostAiBridge(bridge, () => true) as Required<PptxAiBridge> };
}

it("reads and edits whole decks through the host's bridge without the names", () => {
	const { state, host } = page([slide('a', untold(7))]);
	expect(pathsOf(host.getSlides())).toStrictEqual([path(7)]);
	expect(pathsOf(host.getDeckData()!.slides)).toStrictEqual([path(7)]);
	host.applySlidesUpdate((slides) => slides.map((own) => ({ ...own, notes: 'One' })), 'Edit');
	expect(state.slides).toStrictEqual([{ ...slide('a', untold(7)), notes: 'One' }]);
	host.applyDeckData((data) => {
		expect(pathsOf(data.slides)).toStrictEqual([path(7)]);
		return { ...data, slides: [...data.slides, { ...data.slides[0]!, id: 'copy' }] };
	}, 'Copy');
	expect(pathsOf(state.slides)).toStrictEqual([untold(7), untold(7)]);
});

it('are the same for two people in a room nobody described, and an edit renames nothing', () => {
	const factories = {
		createMap: () => new Y.Map(),
		createArray: () => new Y.Array(),
		createText: () => new Y.Text(),
	};
	// The host of the first page filled the room through the document the page then shows.
	const docs = [new Y.Doc(), new Y.Doc()] as const;
	reconcileSlidesInYDoc([slide('a', path(7))], docs[0], factories);
	Y.applyUpdate(docs[1], Y.encodeStateAsUpdate(docs[0]));
	const leave = docs.map((doc) => configureViewerCollaborationMedia(doc, () => undefined));
	const [first, second] = docs.map((doc) => readSlidesFromYDoc(doc));
	expect(pathsOf(first!)).toStrictEqual([path(7)]);
	expect(second![0]!.layoutPath).toMatch(/^room-layout:\w+~:/u);
	expect(hostSlides(second!)).toStrictEqual(hostSlides(first!));

	const { state, host } = page(second!);
	host.applySlidesUpdate(
		([own]) => [
			{ ...own!, notes: 'Edited' },
			{ ...own!, id: 'copy' },
		],
		'Edit',
	);
	reconcileSlidesInYDoc(state.slides, docs[1], factories);
	const room = docs[1].getArray('pptx:slides').toArray() as Y.Map<unknown>[];
	expect(room.map((own) => own.get('layoutPath'))).toStrictEqual([path(7), path(7)]);
	for (const end of leave) end?.();
});
