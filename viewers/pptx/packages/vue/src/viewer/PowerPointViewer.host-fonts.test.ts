import { flushPromises, mount } from '@vue/test-utils';
import type { VueWrapper } from '@vue/test-utils';
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { loadLimitDeck } from '../../../shared/test-utils/load-limits.mjs';
import FontPickers from './components/ribbon/FontPickers.vue';
import PowerPointViewer from './PowerPointViewer.vue';

/** A `FontFace` whose `load()` waits for the test's gate. */
class StubFontFace {
	status = 'unloaded';
	readonly family: string;
	constructor(family: string) {
		this.family = family;
	}
	load(): Promise<this> {
		return gate.then(() => {
			this.status = 'loaded';
			return this;
		});
	}
}

let gate: Promise<void> = Promise.resolve();

/** A `FontFaceSet` stub that records what the viewer adds and removes. */
function stubFontSet() {
	const faces = new Set<unknown>();
	const events = new EventTarget();
	const set = {
		status: 'loaded',
		ready: Promise.resolve(),
		add: vi.fn((face: unknown) => {
			faces.add(face);
			return set;
		}),
		delete: vi.fn((face: unknown) => faces.delete(face)),
		has: (face: unknown) => faces.has(face),
		forEach: (callback: (face: unknown) => void) => faces.forEach((face) => callback(face)),
		check: () => false,
		load: () => Promise.resolve([]),
		addEventListener: events.addEventListener.bind(events),
		removeEventListener: events.removeEventListener.bind(events),
		dispatchEvent: events.dispatchEvent.bind(events),
		[Symbol.iterator]: () => faces.values(),
		faces,
	};
	return set;
}

const ownFonts = Object.getOwnPropertyDescriptor(document, 'fonts');
let fonts: ReturnType<typeof stubFontSet>;
let mounted: VueWrapper | undefined;

beforeEach(() => {
	gate = Promise.resolve();
	vi.stubGlobal('FontFace', StubFontFace);
	fonts = stubFontSet();
	Object.defineProperty(document, 'fonts', { configurable: true, value: fonts });
});

afterEach(() => {
	mounted?.unmount();
	mounted = undefined;
	vi.unstubAllGlobals();
	if (ownFonts) {
		Object.defineProperty(document, 'fonts', ownFonts);
	} else {
		delete (document as { fonts?: unknown }).fonts;
	}
	localStorage.clear();
});

const hostSans = { family: 'HostSans', data: new Uint8Array([0, 1, 0, 0, 1, 2, 3, 4]) };
const hostSerif = { family: 'HostSerif', src: 'data:font/ttf;base64,AAEAAA==' };
const familiesOf = () => [...fonts.faces].map((face) => (face as StubFontFace).family);

async function waitForDeck(): Promise<void> {
	await vi.waitFor(
		async () => {
			await flushPromises();
			expect(mounted!.emitted('load')).toBeTruthy();
		},
		{ timeout: 10000 },
	);
}

describe('powerPointViewer fonts prop', () => {
	it('registers the host fonts before the loaded deck is shown', async () => {
		let release!: () => void;
		gate = new Promise<void>((resolve) => {
			release = resolve;
		});
		const content = await loadLimitDeck(PptxHandler);
		const load = vi.spyOn(PptxHandler.prototype, 'load');
		mounted = mount(PowerPointViewer, {
			props: { content, googleFonts: false, fonts: [hostSans] },
		});
		await vi.waitFor(async () => {
			await flushPromises();
			expect(load).toHaveBeenCalledWith(expect.any(ArrayBuffer), expect.anything());
		});
		// The face is still loading: the deck waits for it (up to 3 s) instead of drawing a stand-in.
		const deadline = Date.now() + 1500;
		while (Date.now() < deadline) {
			await new Promise((resolve) => {
				setTimeout(resolve, 50);
			});
			await flushPromises();
		}
		expect(fonts.add).not.toHaveBeenCalled();
		expect(mounted.emitted('load')).toBeFalsy();
		release();
		await waitForDeck();
		expect(familiesOf()).toStrictEqual(['HostSans']);
		load.mockRestore();
	});

	it('replaces the faces when the prop changes and removes them on unmount', async () => {
		mounted = mount(PowerPointViewer, {
			props: { content: null as unknown as Uint8Array, googleFonts: false, fonts: [hostSans] },
		});
		await vi.waitFor(() => expect(familiesOf()).toStrictEqual(['HostSans']));
		const [first] = fonts.add.mock.calls[0]!;

		// A new array of the same entries registers nothing again.
		await mounted.setProps({ fonts: [{ ...hostSans }] });
		await flushPromises();
		expect(fonts.add).toHaveBeenCalledOnce();

		await mounted.setProps({ fonts: [hostSerif] });
		await vi.waitFor(() => expect(familiesOf()).toStrictEqual(['HostSerif']));
		expect(fonts.delete).toHaveBeenCalledWith(first);

		const [second] = fonts.add.mock.calls[1]!;
		mounted.unmount();
		mounted = undefined;
		expect(fonts.delete).toHaveBeenCalledWith(second);
		expect(familiesOf()).toStrictEqual([]);
	});

	it('lists the host families first in the ribbon font picker', async () => {
		const content = await loadLimitDeck(PptxHandler);
		mounted = mount(PowerPointViewer, {
			props: { content, canEdit: true, googleFonts: false, fonts: [hostSans] },
			attachTo: document.body,
		});
		await waitForDeck();
		await vi.waitFor(async () => {
			await flushPromises();
			const pickers = mounted!.findAllComponents(FontPickers);
			expect(pickers.length).toBeGreaterThan(0);
			for (const picker of pickers) {
				expect(picker.props('customFontFamilies')).toStrictEqual(['HostSans']);
			}
		});
	});
});
