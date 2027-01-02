import type { PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import type { PptxAiBridge } from '../ai/bridge';
import { createPptxAiBridge, type PptxAiBridgePort } from '../ai/bridge-factory';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { configureViewerCollaborationMedia } from './collaboration-slide-publisher';
import { readSlidesFromYDoc } from './collaboration-sync';
import { hostSlide, HostSlides } from './host-slides';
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
const hostSlides = (slides: readonly PptxSlide[]) => new HostSlides(() => 1).slides(slides);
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
		const next = new HostSlides(() => 1).edit(slides, (shown) => {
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
		expect(next.flatMap((own) => Object.getOwnPropertySymbols(own))).toStrictEqual([]);
	});
});

/** A page with the open deck `slides`, and the bridge its host gets. */
function page(slides: PptxSlide[]) {
	const state = { slides, load: 1 };
	const bridge = createPptxAiBridge({
		getSlides: () => state.slides,
		getDeckLoad: () => state.load,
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
	const handle = new HostSlides(() => bridge.getDeckLoad());
	const host = gateHostAiBridge(bridge, () => true, handle) as Required<PptxAiBridge>;
	return { state, host, handle };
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

/** What a host gives back after it kept it: the same objects, or what JSON makes of them. */
const ways = [
	['held', (slides: readonly PptxSlide[]) => [...slides]],
	['JSON', (slides: readonly PptxSlide[]) => JSON.parse(JSON.stringify(slides)) as PptxSlide[]],
] as const;

describe.each(ways)('slides a host gives back later (%s)', (_way, pass) => {
	it('keep the layout of the room when it has arrived under another path since', () => {
		for (const read of ['handle', 'bridge', 'deck data'] as const) {
			const { state, host, handle } = page([slide('a', untold(7)), slide('b', path(1))]);
			const held = pass(
				{
					handle: () => handle.slides(state.slides),
					bridge: () => host.getSlides(),
					'deck data': () => host.getDeckData()!.slides,
				}[read](),
			);
			state.slides = [slide('a', path(12)), slide('b', path(1))];
			host.applySlidesUpdate(() => held.map((own) => ({ ...own, notes: 'Late' })), 'Edit');
			expect(pathsOf(state.slides)).toStrictEqual([untold(7), path(1)]);
			expect(state.slides[0]!.notes).toBe('Late');
			state.slides = [slide('a', path(12)), slide('b', path(1))];
			host.applyDeckData((data) => ({ ...data, slides: held }), 'Edit');
			expect(pathsOf(state.slides)).toStrictEqual([untold(7), path(1)]);
		}
	});

	it('keep it when they were removed in between', () => {
		const { state, host } = page([slide('a', untold(7)), slide('b', path(1))]);
		let held: PptxSlide[] = [];
		host.applySlidesUpdate((slides) => {
			held = pass(slides.slice(0, 1));
			return slides.slice(1);
		}, 'Remove');
		expect(pathsOf(state.slides)).toStrictEqual([path(1)]);
		host.applySlidesUpdate((slides) => [...held, ...slides], 'Put back');
		expect(pathsOf(state.slides)).toStrictEqual([untold(7), path(1)]);
	});

	it('keep it when two rooms or two sessions gave one path to different layouts', () => {
		const other = `room-layout:ffffffff~:${path(7)}`;
		const { state, host } = page([slide('a', untold(7)), slide('b', other)]);
		host.applySlidesUpdate((slides) => pass(slides), 'Edit');
		expect(pathsOf(state.slides)).toStrictEqual([untold(7), other]);
	});

	it('stay on the own layout that was chosen for them', () => {
		const { state, host } = page([slide('a', untold(7)), slide('b', path(7))]);
		host.applySlidesUpdate((slides) => pass(slides), 'Edit');
		expect(pathsOf(state.slides)).toStrictEqual([untold(7), path(7)]);
		// Also after it had the mark of the room.
		host.getSlides();
		state.slides = [slide('a', path(7)), slide('b', path(7))];
		const held = pass(host.getSlides());
		host.applySlidesUpdate(() => held, 'Edit');
		expect(pathsOf(state.slides)).toStrictEqual([path(7), path(7)]);
	});
});

describe('a copy a host makes', () => {
	const copyOf = (source: number, slides: PptxSlide[], pass = (own: PptxSlide) => own) => {
		const { state, host } = page(slides);
		host.applySlidesUpdate((own) => [...own, { ...pass(own[source]!), id: 'copy' }], 'Copy');
		return state.slides.at(-1)!.layoutPath;
	};
	const json = (own: PptxSlide) => JSON.parse(JSON.stringify(own)) as PptxSlide;

	it('has the layout of the slide it is of', () => {
		const slides = [slide('a', untold(7)), slide('b', path(7)), slide('c', onItsWay)];
		expect(copyOf(0, slides)).toBe(untold(7));
		expect(copyOf(1, slides)).toBe(path(7));
		expect(copyOf(2, slides)).toBe(onItsWay);
	});

	it('has the one that was shown when JSON hid its source and the slides do not agree', () => {
		expect(copyOf(0, [slide('a', untold(7))], json)).toBe(untold(7));
		expect(copyOf(1, [slide('a', untold(7)), slide('b', path(7))], json)).toBe(path(7));
		const other = `room-layout:ffffffff~:${path(7)}`;
		expect(copyOf(0, [slide('a', untold(7)), slide('b', other)], json)).toBe(path(7));
	});
});

describe('a layout a host chooses', () => {
	it('is the one the slide gets, also the own one of the path that stood in', () => {
		const { state, host } = page([slide('a', untold(7))]);
		const choose = (layoutPath: string) =>
			host.applySlidesUpdate((slides) => slides.map((own) => ({ ...own, layoutPath })), 'Layout');
		choose(path(2));
		expect(pathsOf(state.slides)).toStrictEqual([path(2)]);
		choose(path(7));
		expect(pathsOf(state.slides)).toStrictEqual([path(7)]);
	});
});

describe('what is remembered', () => {
	it('ends with the document', () => {
		const { state, host } = page([slide('a', untold(7))]);
		const held = host.getSlides();
		state.load = 2;
		state.slides = [slide('a', path(1))];
		host.applySlidesUpdate(() => held, 'Edit');
		expect(pathsOf(state.slides)).toStrictEqual([path(7)]);
	});

	it('is the latest of a bounded number, and no endless name', () => {
		const handle = new HostSlides(() => 1);
		const restored = (id: string, index: number) =>
			handle.edit([], () => [slide(id, path(index))])[0]!.layoutPath;
		handle.slides([slide('first', untold(7))]);
		handle.slides(Array.from({ length: 1999 }, (_, index) => slide(`s${index}`, untold(7))));
		expect(restored('first', 7)).toBe(untold(7));
		handle.slides([slide('first', untold(7))]);
		handle.slides([slide('one more', untold(7))]);
		expect(restored('first', 7)).toBe(untold(7));
		expect(restored('s0', 7)).toBe(path(7));
		const long = 'x'.repeat(2000);
		handle.slides([slide(long, untold(7))]);
		expect(restored(long, 7)).toBe(path(7));
	});

	it('does not depend on how often an edit runs', () => {
		const handle = new HostSlides(() => 1);
		const slides = [slide('a', untold(7)), slide('b', path(7))];
		const edit = (own: PptxSlide[]) => [...own, { ...own[1]!, id: 'copy' }];
		expect(handle.edit(slides, edit)).toStrictEqual(handle.edit(slides, edit));
	});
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
