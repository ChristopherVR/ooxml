// @vitest-environment jsdom
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook, saveXlsx } from 'ooxml-core/xlsx';
import type { EditorContext, GridController } from 'ooxml-core/xlsx/ui';
import { createHostFonts, type HostFont } from '../fonts/host-fonts';
import type { EditorCore } from './editor-core';

// The grid is a double whose `remeasure` is the text layout the host fonts must trigger.
const remeasure = vi.fn();
vi.mock('./modules', () => ({
	installCommands: () => () => undefined,
	mountGrid: (ctx: EditorContext, container: HTMLElement) => {
		container.append(container.ownerDocument.createElement('div'));
		const grid: GridController & { remeasure: () => void } = {
			focus: () => undefined,
			scrollTo: () => undefined,
			invalidate: () => undefined,
			beginEdit: () => undefined,
			commitEdit: () => true,
			cancelEdit: () => undefined,
			isEditing: () => false,
			measureText: (text) => text.length * 7,
			zoom: () => 100,
			setZoom: () => undefined,
			remeasure,
		};
		ctx.attachGrid(grid);
		return () => undefined;
	},
	mountFormulaBar: () => () => undefined,
	mountSheetTabs: () => () => undefined,
	mountPageViews: () => ({ refresh: () => undefined, destroy: () => undefined }),
}));

const { XlsxEditorElement, defineXlsxEditor } = await import('./index');
type Editor = InstanceType<typeof XlsxEditorElement>;

/** Releases every stub face still loading. */
let release: () => void = () => undefined;
let gate: Promise<void> = Promise.resolve();

/** A `FontFace` stub whose load waits for {@link release}. */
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

/** The document's `FontFaceSet`: an event target with the set methods the helper uses. */
function stubFontSet() {
	const faces = new Set<StubFace>();
	const set = Object.assign(new EventTarget(), {
		add: (face: StubFace) => faces.add(face),
		delete: (face: StubFace) => faces.delete(face),
		has: (face: StubFace) => faces.has(face),
	});
	Object.defineProperty(document, 'fonts', { configurable: true, value: set });
	return faces;
}

const nextFrame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
const settle = async () => {
	await new Promise<void>((resolve) => setTimeout(resolve, 0));
	await nextFrame();
	await new Promise<void>((resolve) => setTimeout(resolve, 0));
};
const families = (faces: Set<StubFace>) => [...faces].map((face) => face.family);
const font = (family: string): HostFont => ({ family, data: new Uint8Array([0, 1, 0, 0]) });

let faces: Set<StubFace>;

beforeAll(() => defineXlsxEditor());
beforeEach(() => {
	vi.stubGlobal('FontFace', StubFace);
	faces = stubFontSet();
	gate = Promise.resolve();
	remeasure.mockClear();
});
afterEach(async () => {
	document.body.replaceChildren();
	// Let disconnectedCallback's deferred hostFonts.park() finish before the next test installs a new FontFaceSet.
	await settle();
	delete (document as { fonts?: unknown }).fonts;
	vi.unstubAllGlobals();
	vi.restoreAllMocks();
});

function mount(): Editor {
	const element = document.createElement('xlsx-editor') as Editor;
	document.body.append(element);
	return element;
}

describe('<xlsx-editor> fonts', () => {
	it('registers the host fonts before a loaded workbook is first shown', async () => {
		gate = new Promise<void>((resolve) => (release = resolve));
		const element = mount();
		element.fonts = [font('Acme')];
		const shownWith: string[][] = [];
		element.addEventListener('workbook-change', () => shownWith.push(families(faces)));
		// `prepare` (the webfont wait) runs once the file is parsed, right before it is shown.
		const { core } = element as unknown as { core: EditorCore };
		let parsed: () => void = () => undefined;
		const parsing = new Promise<void>((resolve) => (parsed = resolve));
		const prepare = core.webfonts.prepare.bind(core.webfonts);
		vi.spyOn(core.webfonts, 'prepare').mockImplementation((workbook) => {
			parsed();
			return prepare(workbook);
		});
		const bytes = await saveXlsx(createWorkbook());
		const loading = element.load(bytes, 'Fonts.xlsx');
		await parsing;
		await settle();
		// The file is parsed but its face is still loading: nothing is shown yet.
		expect(element.loading).toBe(true);
		expect(shownWith).toStrictEqual([]);
		release();
		await loading;
		expect(shownWith).toStrictEqual([['Acme']]);
		expect(element.fonts).toHaveLength(1);
	});

	it('removes the old faces and lays text out again when the option changes', async () => {
		const element = mount();
		const acme = font('Acme');
		element.fonts = [acme];
		await element.load(await saveXlsx(createWorkbook()), 'Fonts.xlsx');
		await settle();
		const before = remeasure.mock.calls.length;
		const added = [...faces][0];

		// A re-render with a new array of the same entries changes nothing.
		element.fonts = [acme];
		await settle();
		expect(remeasure).toHaveBeenCalledTimes(before);
		expect([...faces][0]).toBe(added);

		element.fonts = [font('Brand')];
		await settle();
		expect(families(faces)).toStrictEqual(['Brand']);
		expect(remeasure.mock.calls.length).toBeGreaterThan(before);

		const removed = remeasure.mock.calls.length;
		element.fonts = null;
		await settle();
		expect(faces.size).toBe(0);
		expect(remeasure.mock.calls.length).toBeGreaterThan(removed);
	});

	it('removes its faces once disconnected and registers them again on reconnect', async () => {
		const element = mount();
		element.fonts = [font('Acme')];
		await element.load(await saveXlsx(createWorkbook()), 'Fonts.xlsx');
		// Moved between parents within one task: the faces stay.
		element.remove();
		document.body.append(element);
		await settle();
		expect(families(faces)).toStrictEqual(['Acme']);

		element.remove();
		await settle();
		expect(faces.size).toBe(0);

		remeasure.mockClear();
		document.body.append(element);
		await settle();
		expect(families(faces)).toStrictEqual(['Acme']);
		expect(remeasure).toHaveBeenCalled();
	});

	it('measures again when another editor of the page changes the host fonts', async () => {
		const element = mount();
		await element.load(await saveXlsx(createWorkbook()), 'One.xlsx');
		await settle();
		remeasure.mockClear();
		// Another editor's host fonts on the same document (this one has no `fonts` of its own).
		const other = createHostFonts(() => document.fonts);
		await other.set([font('Shared')]);
		await settle();
		expect(remeasure).toHaveBeenCalledTimes(1);
		other.dispose();
		await settle();
		expect(faces.size).toBe(0);
		expect(remeasure).toHaveBeenCalledTimes(2);
		expect(element.fonts).toBeUndefined();
	});
});
