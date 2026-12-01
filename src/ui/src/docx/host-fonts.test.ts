// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createDocument, saveDocx, type DocumentModel } from 'ooxml-core/docx';
import type { HostFont } from '../fonts/host-fonts';
import type { EditorCore } from './editor-core';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();

/** A `FontFace` whose load the test finishes, so "before the first layout" can be observed. */
class DeferredFace {
	static pending: Array<() => void> = [];
	status = 'unloaded';
	constructor(
		readonly family: string,
		readonly source: unknown,
		readonly descriptors: FontFaceDescriptors = {},
	) {}
	load(): Promise<this> {
		return new Promise((resolve) => {
			DeferredFace.pending.push(() => {
				this.status = 'loaded';
				resolve(this);
			});
		});
	}
	static finishAll(): void {
		for (const finish of DeferredFace.pending.splice(0)) finish();
	}
}

/** `document.fonts` for jsdom: an event target that holds faces. */
function installFontSet() {
	const target = new EventTarget();
	const faces = new Set<DeferredFace>();
	Object.assign(target, {
		add: (face: DeferredFace) => faces.add(face),
		delete: (face: DeferredFace) => faces.delete(face),
		has: (face: DeferredFace) => faces.has(face),
	});
	Object.defineProperty(document, 'fonts', { value: target, configurable: true });
	return faces;
}

function acmeDocument(text: string): DocumentModel {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text, fontFamily: 'Acme Sans' }] }];
	return model;
}

const acme = (first = 0): HostFont => ({
	family: 'Acme Sans',
	data: new Uint8Array([first, 1, 0, 0]),
});
const coreOf = (editor: DocxEditorElement) => (editor as unknown as { core: EditorCore }).core;
const flush = () => new Promise((resolve) => setTimeout(resolve, 0));

describe('<docx-editor> fonts', () => {
	let faces: Set<DeferredFace>;
	beforeEach(() => {
		vi.stubGlobal('FontFace', DeferredFace);
		faces = installFontSet();
	});
	afterEach(async () => {
		DeferredFace.finishAll();
		document.body.replaceChildren();
		// Let disconnectedCallback's deferred hostFonts release finish before the next test installs a new FontFaceSet.
		await flush();
		delete (document as { fonts?: unknown }).fonts;
		vi.unstubAllGlobals();
		vi.restoreAllMocks();
	});

	it('registers the host fonts before a loaded document is first laid out', async () => {
		const bytes = await saveDocx(acmeDocument('Measured with Acme'));
		// An editor without host fonts loads the file once first, so the loader is warm and the
		// second load below is quick (well inside the bounded wait for slow host fonts).
		const reference = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(reference);
		await reference.load(bytes);
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		editor.fonts = [acme()];
		const loading = editor.load(bytes);
		// The reference loads the same file to the end meanwhile.
		await reference.load(bytes);
		expect(reference.shadowRoot!.textContent).toContain('Measured with Acme');
		await flush();
		// The face is still loading: the document is not shown (nor measured) yet.
		expect(editor.loading).toBe(true);
		expect(editor.shadowRoot!.textContent).not.toContain('Measured with Acme');
		expect(faces.size).toBe(0);
		DeferredFace.finishAll();
		await loading;
		expect([...faces].map((face) => [face.family, face.status])).toEqual([['Acme Sans', 'loaded']]);
		expect(editor.shadowRoot!.textContent).toContain('Measured with Acme');
	});

	it('lays Print Layout out again when the fonts change, without a loadingdone event', async () => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		await editor.load(await saveDocx(acmeDocument('Print Layout text')));
		const core = coreOf(editor);
		core.pages.setViewMode('print');
		const printLayout = core.shell.printLayout!;
		const before = printLayout.layoutVersion();
		const first = acme();
		editor.fonts = [first];
		DeferredFace.finishAll();
		await core.hostFonts.ready;
		expect(printLayout.layoutVersion()).toBe(before + 1);
		expect(faces.size).toBe(1);
		const [old] = faces;

		// The same entries in a new array change nothing.
		editor.fonts = [first];
		await core.hostFonts.ready;
		expect(printLayout.layoutVersion()).toBe(before + 1);

		// A new file replaces the old face and lays out again.
		editor.fonts = [acme(1)];
		DeferredFace.finishAll();
		await core.hostFonts.ready;
		expect(faces.has(old!)).toBe(false);
		expect(faces.size).toBe(1);
		expect(printLayout.layoutVersion()).toBe(before + 2);

		editor.fonts = null;
		await core.hostFonts.ready;
		expect(faces.size).toBe(0);
		expect(printLayout.layoutVersion()).toBe(before + 3);
	});

	it('removes its faces when it leaves the page and registers them again on return', async () => {
		vi.useFakeTimers();
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		editor.fonts = [acme()];
		DeferredFace.finishAll();
		await vi.runAllTimersAsync();
		expect(faces.size).toBe(1);
		// A move between parents keeps them.
		editor.remove();
		document.body.append(editor);
		await vi.runAllTimersAsync();
		expect(faces.size).toBe(1);
		editor.remove();
		await vi.runAllTimersAsync();
		expect(faces.size).toBe(0);
		document.body.append(editor);
		DeferredFace.finishAll();
		await vi.runAllTimersAsync();
		expect(faces.size).toBe(1);
		expect(editor.fonts).toHaveLength(1);
		vi.useRealTimers();
	});
});
