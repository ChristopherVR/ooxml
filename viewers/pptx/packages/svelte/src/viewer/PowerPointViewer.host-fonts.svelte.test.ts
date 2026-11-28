import { PptxHandler } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { loadLimitDeck } from '../../../shared/test-utils/load-limits.mjs';
import PowerPointViewer from './PowerPointViewer.svelte';
import type { PowerPointViewerProps } from './types';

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
const cleanups: Array<() => void> = [];

beforeEach(() => {
	gate = Promise.resolve();
	vi.stubGlobal('FontFace', StubFontFace);
	fonts = stubFontSet();
	Object.defineProperty(document, 'fonts', { configurable: true, value: fonts });
});

afterEach(() => {
	for (const cleanup of cleanups.splice(0)) {
		cleanup();
	}
	vi.unstubAllGlobals();
	if (ownFonts) {
		Object.defineProperty(document, 'fonts', ownFonts);
	} else {
		delete (document as { fonts?: unknown }).fonts;
	}
	document.body.replaceChildren();
	localStorage.clear();
});

const hostSans = { family: 'HostSans', data: new Uint8Array([0, 1, 0, 0, 1, 2, 3, 4]) };
const hostSerif = { family: 'HostSerif', src: 'data:font/ttf;base64,AAEAAA==' };
const familiesOf = () => [...fonts.faces].map((face) => (face as StubFontFace).family);

function mountViewer(props: PowerPointViewerProps) {
	const target = document.createElement('div');
	document.body.append(target);
	const instance = mount(PowerPointViewer, { target, props });
	let mounted = true;
	const destroy = () => {
		if (!mounted) {
			return;
		}
		mounted = false;
		void unmount(instance);
	};
	cleanups.push(destroy);
	flushSync();
	return destroy;
}

describe('powerPointViewer fonts prop', () => {
	it('registers the host fonts before the loaded deck is shown', async () => {
		let release!: () => void;
		gate = new Promise<void>((resolve) => {
			release = resolve;
		});
		const source = await loadLimitDeck(PptxHandler);
		const load = vi.spyOn(PptxHandler.prototype, 'load');
		const onload = vi.fn();
		mountViewer({ source, googleFonts: false, fonts: [hostSans], onload });
		await vi.waitFor(() =>
			expect(load).toHaveBeenCalledWith(expect.any(ArrayBuffer), expect.anything()),
		);
		// The face is still loading: the deck waits for it (up to 3 s) instead of drawing a stand-in.
		await new Promise((resolve) => {
			setTimeout(resolve, 1500);
		});
		flushSync();
		expect(fonts.add).not.toHaveBeenCalled();
		expect(onload).not.toHaveBeenCalled();
		release();
		await vi.waitFor(() => expect(onload).toHaveBeenCalledOnce(), { timeout: 10000 });
		expect(familiesOf()).toStrictEqual(['HostSans']);
		load.mockRestore();
	});

	it('replaces the faces when the prop changes and removes them on destroy', async () => {
		const props = $state<PowerPointViewerProps>({
			source: null,
			googleFonts: false,
			fonts: [hostSans],
		});
		const destroy = mountViewer(props);
		await vi.waitFor(() => expect(familiesOf()).toStrictEqual(['HostSans']));
		const [first] = fonts.add.mock.calls[0]!;

		// A new array of the same entries registers nothing again.
		props.fonts = [{ ...hostSans }];
		flushSync();
		await Promise.resolve();
		expect(fonts.add).toHaveBeenCalledOnce();

		props.fonts = [hostSerif];
		flushSync();
		await vi.waitFor(() => expect(familiesOf()).toStrictEqual(['HostSerif']));
		expect(fonts.delete).toHaveBeenCalledWith(first);

		const [second] = fonts.add.mock.calls[1]!;
		destroy();
		expect(fonts.delete).toHaveBeenCalledWith(second);
		expect(familiesOf()).toStrictEqual([]);
	});
});
