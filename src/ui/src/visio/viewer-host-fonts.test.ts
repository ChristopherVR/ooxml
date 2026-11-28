// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import { mountViewer } from './binding';
import { createVsdxFixture } from './__fixtures__/fixture.mjs';
import { ViewerHostFonts } from './viewer-host-fonts';
import { registerPrintFonts } from './viewer-print-fonts';

/** Every stub face waits for this gate, so a test decides when the host's faces have loaded. */
let gate: Promise<void> = Promise.resolve();
class StubFace {
	status = 'unloaded';
	constructor(
		readonly family: string,
		readonly source: unknown,
		readonly descriptors: FontFaceDescriptors = {},
	) {}
	load(): Promise<this> {
		return gate.then(() => {
			this.status = 'loaded';
			return this;
		});
	}
}
/** A `FontFaceSet` stand-in: the faces it holds, and the events a real set dispatches. */
class StubSet extends EventTarget {
	readonly faces = new Set<StubFace>();
	readonly add = vi.fn((face: StubFace) => {
		this.faces.add(face);
		return this;
	});
	delete(face: StubFace): boolean {
		return this.faces.delete(face);
	}
	has(face: StubFace): boolean {
		return this.faces.has(face);
	}
	get families(): string[] {
		return [...this.faces].map((face) => face.family);
	}
}

let fonts: StubSet;
beforeEach(() => {
	gate = Promise.resolve();
	vi.stubGlobal('FontFace', StubFace);
	fonts = new StubSet();
	Object.defineProperty(document, 'fonts', { configurable: true, value: fonts });
});
afterEach(() => {
	delete (document as { fonts?: unknown }).fonts;
	vi.unstubAllGlobals();
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

const bytes = (first = 0) => new Uint8Array([first, 1, 0, 0]);
const tick = () => new Promise((resolve) => setTimeout(resolve, 0));
const mount = (options: Parameters<typeof mountViewer>[1]) => {
	const host = document.body.appendChild(document.createElement('div'));
	const viewer = mountViewer(host, options);
	const paper = () => viewer.element.shadowRoot!.querySelector('svg.paper');
	return { host, viewer, paper };
};

describe('<visio-viewer> fonts', () => {
	it('registers the host faces before a loaded drawing is first laid out and painted', async () => {
		let release!: () => void;
		gate = new Promise((resolve) => (release = resolve));
		const { viewer, paper } = mount({ fonts: [{ family: 'Acme', data: bytes() }] });
		// The faces each time the controller shows a drawing (the first show is the first layout).
		const facesWhenShown: string[][] = [];
		viewer.controller.subscribe((state) => {
			if (state.document && !facesWhenShown.length) facesWhenShown.push(fonts.families);
		});
		const loading = viewer.load(await createVsdxFixture('Named'));
		// Parsed by now, but not shown: the drawing waits for the host's faces.
		await new Promise((resolve) => setTimeout(resolve, 300));
		expect(viewer.element.document).toBeNull();
		expect(paper()).toBeNull();
		release();
		await loading;
		expect(facesWhenShown).toEqual([['Acme']]);
		expect(paper()).not.toBeNull();
		viewer.destroy();
	});

	it('removes the old faces and lays the text out again when the option changes', async () => {
		const data = bytes(2);
		const { viewer, paper } = mount({
			document: demoDocument,
			fonts: [{ family: 'Acme', data: bytes() }],
		});
		await vi.waitFor(() => expect(fonts.families).toEqual(['Acme']));
		await tick();
		const old = [...fonts.faces][0]!;
		const before = paper();
		expect(before).not.toBeNull();
		viewer.element.fonts = [{ family: 'Brand', data, bold: true }];
		// Removed at once, before the new face has loaded.
		expect(fonts.has(old)).toBe(false);
		await vi.waitFor(() => expect(paper()).not.toBe(before));
		expect(fonts.families).toEqual(['Brand']);
		// A re-render passing a new array of the same files registers and redraws nothing.
		const added = fonts.add.mock.calls.length;
		await tick();
		const after = paper();
		viewer.element.fonts = [{ family: 'Brand', data, bold: true }];
		await tick();
		expect(fonts.add.mock.calls.length).toBe(added);
		expect(paper()).toBe(after);
		// Clearing the option removes them and redraws with the fallback faces.
		viewer.element.fonts = null;
		expect(fonts.faces.size).toBe(0);
		await vi.waitFor(() => expect(paper()).not.toBe(after));
		viewer.destroy();
	});

	it('removes its faces while disconnected and when destroyed, and registers them on reconnect', async () => {
		const { host, viewer } = mount({
			document: demoDocument,
			fonts: [{ family: 'Acme', data: bytes() }],
		});
		await vi.waitFor(() => expect(fonts.families).toEqual(['Acme']));
		viewer.element.remove();
		expect(fonts.faces.size).toBe(0);
		host.append(viewer.element);
		await vi.waitFor(() => expect(fonts.families).toEqual(['Acme']));
		viewer.destroy();
		expect(fonts.faces.size).toBe(0);
	});

	it('leaves a FontFace the host had already added to the page', async () => {
		const face = new StubFace('Owned', 'local') as unknown as FontFace;
		fonts.faces.add(face as unknown as StubFace);
		const { viewer } = mount({ document: demoDocument, fonts: [face] });
		await tick();
		viewer.destroy();
		expect(fonts.has(face as unknown as StubFace)).toBe(true);
	});

	it('registers the faces in the print frame before File > Print prints, and removes them after', async () => {
		const frameSets: StubSet[] = [];
		const printed: string[][] = [];
		const contentDocument = Object.getOwnPropertyDescriptor(
			HTMLIFrameElement.prototype,
			'contentDocument',
		)!;
		const contentWindow = Object.getOwnPropertyDescriptor(
			HTMLIFrameElement.prototype,
			'contentWindow',
		)!;
		vi.spyOn(HTMLIFrameElement.prototype, 'contentDocument', 'get').mockImplementation(function (
			this: HTMLIFrameElement,
		) {
			const doc = contentDocument.get!.call(this) as Document | null;
			if (doc && !('fonts' in doc)) {
				const set = new StubSet();
				frameSets.push(set);
				Object.defineProperty(doc, 'fonts', { configurable: true, value: set });
			}
			return doc;
		});
		vi.spyOn(HTMLIFrameElement.prototype, 'contentWindow', 'get').mockImplementation(function (
			this: HTMLIFrameElement,
		) {
			const view = contentWindow.get!.call(this) as Window | null;
			if (view)
				view.print = () =>
					printed.push((this.contentDocument!.fonts as unknown as StubSet).families);
			return view;
		});
		const { viewer } = mount({
			document: demoDocument,
			fonts: [{ family: 'Acme', data: bytes() }],
		});
		await vi.waitFor(() => expect(fonts.families).toEqual(['Acme']));
		const print = viewer.element.shadowRoot!.querySelector<HTMLButtonElement>(
			'[data-backstage-action="print"]',
		)!;
		expect(print.disabled).toBe(false);
		print.click();
		await vi.waitFor(() => expect(printed).toEqual([['Acme']]));
		const frame = document.body.querySelector('iframe')!;
		frame.contentWindow!.dispatchEvent(new Event('afterprint'));
		expect(frameSets[0]!.faces.size).toBe(0);
		expect(document.body.querySelector('iframe')).toBeNull();
		// The page's own registration is untouched by the print frame's.
		expect(fonts.families).toEqual(['Acme']);
		viewer.destroy();
	});
});

describe('ViewerHostFonts', () => {
	it('waits for nothing without fonts, and merges the PDF files host first', async () => {
		const relayout = vi.fn();
		const host = new ViewerHostFonts(() => fonts as unknown as FontFaceSet, relayout);
		expect(host.beforeShow()).toBeUndefined();
		const data = bytes();
		host.option = [{ family: 'Acme', data }, new StubFace('Face', 'local') as unknown as FontFace];
		await host.beforeShow();
		expect(relayout).toHaveBeenCalledTimes(1);
		const legacy = { family: 'Acme', data: bytes(9) };
		const other = { family: 'Other', data: bytes(8) };
		// A FontFace holds no readable bytes; a `fonts` entry wins over `pdfFonts` for its family.
		expect(await host.pdfFonts([legacy, other])).toEqual([{ family: 'Acme', data }, other]);
		host.dispose();
		expect(fonts.faces.size).toBe(0);
	});

	it('shows the drawing anyway once the bounded wait runs out', async () => {
		vi.useFakeTimers();
		try {
			gate = new Promise(() => {});
			const host = new ViewerHostFonts(
				() => fonts as unknown as FontFaceSet,
				() => {},
			);
			host.option = [{ family: 'Slow', src: 'https://fonts.example.test/slow.woff2' }];
			const wait = host.beforeShow()!;
			let done = false;
			void wait.then(() => (done = true));
			await vi.advanceTimersByTimeAsync(2999);
			expect(done).toBe(false);
			await vi.advanceTimersByTimeAsync(1);
			expect(done).toBe(true);
			host.dispose();
		} finally {
			vi.useRealTimers();
		}
	});
});

describe('registerPrintFonts', () => {
	it('registers nothing without fonts or a font set', () => {
		const frame = { fonts: new StubSet() } as unknown as Document;
		expect(registerPrintFonts(frame, [])).toBeUndefined();
		expect(registerPrintFonts({} as Document, [{ family: 'Acme', data: bytes() }])).toBeUndefined();
	});

	it('falls back to the byte and URL entries when the frame refuses a FontFace', async () => {
		const set = new StubSet();
		set.add.mockImplementation((face: StubFace) => {
			if (face.source === 'foreign') throw new TypeError('wrong document');
			set.faces.add(face);
			return set;
		});
		const foreign = new StubFace('Foreign', 'foreign') as unknown as FontFace;
		const registered = registerPrintFonts({ fonts: set } as unknown as Document, [
			foreign,
			{ family: 'Acme', data: bytes() },
		])!;
		await registered.ready;
		expect(set.families).toEqual(['Acme']);
		registered.dispose();
		expect(set.faces.size).toBe(0);
	});
});
