// @vitest-environment jsdom
// No file is written from the middle of a macro of the document.
import type { DocumentStorage } from 'ooxml-core/embedding';
import { loadDocx } from 'ooxml-core/docx';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import {
	endsAfter,
	macroOf,
	pause,
	useTestSandbox,
	withTwoSteps,
} from '../vba/__fixtures__/half-way';
import { DocxEditorElement, registerDocxEditor } from './index';
import { Attention } from './live/busy';
import { coreOf, fileOf, openEditor, textsOf } from './live/test-editor';

registerDocxEditor();

const urls = { create: URL.createObjectURL, revoke: URL.revokeObjectURL };
beforeEach(() => {
	useTestSandbox();
	vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
});
afterEach(() => {
	Object.assign(URL, { createObjectURL: urls.create, revokeObjectURL: urls.revoke });
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

async function open() {
	const bytes = await withTwoSteps(
		'word',
		await fileOf('One', 'Two'),
		'ActiveDocument.Paragraphs(1).Range.InsertBefore "first "',
		'ActiveDocument.Paragraphs(2).Range.InsertBefore "second "',
	);
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	await editor.load(bytes, 'Report.docm');
	return { editor, core: coreOf(editor), macro: macroOf(editor) };
}
type Opened = Awaited<ReturnType<typeof open>>;
async function halfWay() {
	const t = await open();
	await t.macro.start();
	return t;
}
const texts = async (bytes: Uint8Array | undefined) => textsOf((await loadDocx(bytes!)).model);
const DONE = ['first One', 'second Two'];

/** What `save` stores or downloads. */
const written =
	(save: (t: Opened) => Promise<unknown>, isStored = true) =>
	async (t: Opened) => {
		let bytes: Uint8Array | undefined;
		if (isStored) {
			const storage: DocumentStorage = { save: async (saved) => void (bytes = saved) };
			t.editor.storage = storage;
		} else {
			Object.assign(URL, {
				createObjectURL: (blob: Blob) => {
					const reader = new FileReader();
					reader.onload = () => (bytes = new Uint8Array(reader.result as ArrayBuffer));
					reader.readAsArrayBuffer(blob);
					return 'blob:1';
				},
				revokeObjectURL: () => undefined,
			});
		}
		await save(t);
		await expect.poll(() => bytes, { timeout: 10_000 }).toBeDefined();
		return bytes;
	};
const chrome = (t: Opened) => t.core.shell.chrome!;
type Hidden = { serializeDocument(recovery: boolean): Promise<Uint8Array> };

const WRITES: [string, (t: Opened) => Promise<Uint8Array | undefined>][] = [
	['Save', written((t) => chrome(t).run('save'))],
	['Save As', written((t) => chrome(t).run('saveAs', 'Copy.docm'))],
	['a downloaded Save', written((t) => chrome(t).run('save'), false)],
	['Export', written((t) => chrome(t).run('export'), false)],
	['download()', written((t) => t.editor.download(), false)],
	['saveBytes() of the host', (t) => t.editor.saveBytes()],
	['a copy for the host', (t) => t.editor.saveBytes({ copy: true })],
	[
		'the recovery copy, and a version for live changes',
		(t) => (t.editor as unknown as Hidden).serializeDocument(true),
	],
];

it.each(WRITES)('%s waits for a macro that runs', async (_name, write) => {
	const t = await halfWay();
	expect(await texts(await endsAfter(t.macro, () => write(t)))).toEqual(DONE);
	expect(chrome(t).saving).toBe(false);
});

it('waits with save() of the host too', async () => {
	const t = await halfWay();
	const save = vi.spyOn(t.editor, 'saveBytes');
	await endsAfter(t.macro, () => t.editor.save());
	expect(await texts(await save.mock.results[0]!.value)).toEqual(DONE);
});

it.each([
	['Save', written((t: Opened) => chrome(t).run('save'))],
	['download()', written((t: Opened) => t.editor.download(), false)],
])('is saved after %s, which contains what the macro wrote', async (_name, save) => {
	const t = await halfWay();
	expect(t.editor.dirty).toBe(true);
	await endsAfter(t.macro, () => save(t));
	expect(t.editor.dirty).toBe(false);
});

it('writes again when a macro ran while the file was being written', async () => {
	const t = await open();
	await t.macro.enable();
	const saved = t.editor.saveBytes();
	t.macro.run();
	await expect.poll(t.macro.ok).toBeTruthy();
	await pause();
	t.macro.ok()!.click();
	expect(await texts(await saved)).toEqual(DONE);
});

it('stores nothing when the document is replaced while a save waits', async () => {
	const t = await halfWay();
	const save = vi.fn(async () => undefined);
	t.editor.storage = { save };
	const saving = chrome(t).run('save');
	const failed = expect(t.editor.saveBytes()).rejects.toThrow('The document changed during save.');
	await pause();
	await t.editor.load(await fileOf('Other'), 'Other.docx');
	await failed;
	await saving;
	expect(save).not.toHaveBeenCalled();
	expect(chrome(t).saving).toBe(false);
	expect(await texts(await t.editor.saveBytes())).toEqual(['Other']);
});

it('stores nothing with a close, which asks after the message box of the macro', async () => {
	const t = await halfWay();
	const save = vi.fn(async () => undefined);
	t.editor.storage = { save };
	const closing = chrome(t).run('close');
	await pause();
	t.macro.ok()!.click();
	const discard = () =>
		t.editor
			.shadowRoot!.querySelector('office-ui-message-dialog')
			?.shadowRoot?.querySelector<HTMLElement>('button.confirm');
	await expect.poll(discard).toBeTruthy();
	discard()!.click();
	await closing;
	await pause();
	expect(save).not.toHaveBeenCalled();
	expect(t.core.vba.busy).toBe(false);
	expect(await texts(await t.editor.saveBytes())).toEqual(['']);
});

it('does not save or show other versions by itself while a macro runs', async () => {
	const t = await halfWay();
	const attention = new Attention(t.core);
	t.editor.shadowRoot!.querySelector('office-ui-vba-macros-dialog')?.remove();
	expect(attention.isBlocking).toBe(true);
	t.macro.ok()!.click();
	await expect.poll(() => attention.isBlocking).toBe(false);
	attention.stop();
});

it('starts to write within the call while no macro runs', async () => {
	const editor = await openEditor(await fileOf('One'));
	const saved = editor.saveBytes();
	const { view } = coreOf(editor);
	view!.dispatch(view!.state.tr.insertText('later ', 1));
	expect(await texts(await saved)).toEqual(['One']);
});
