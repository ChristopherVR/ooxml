// @vitest-environment jsdom
// An approved assistant edit on the real Word and Excel elements, through the same live host and
// tools the bindings use: it changes the open document, it does not open another file.
import { afterEach, describe, expect, it, vi } from 'vitest';
import { automationTools, createLiveToolHost, liveEditorFromElement } from 'ooxml-core/automation';
import { createDocument, loadDocx, saveDocx, type DocumentModel } from 'ooxml-core/docx';
import type {
	CloudOpenedFile,
	DocumentRecoveryEntry,
	DocumentSaveMeta,
	DocumentStorage,
} from 'ooxml-core/embedding';
import { createEditSession, createWorkbook, saveXlsx } from 'ooxml-core/xlsx';
import { loadWorkbook, saveWorkbook } from 'ooxml-core/xlsx/load';
import JSZip from 'jszip';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore as WordCore } from '../docx/editor-core';
import { registerDocxEditor } from '../docx/index';
import { protectCopies } from '../docx/protected-copies';
import type { EditorCore as ExcelCore } from '../xlsx/editor-core';
import { isSaving, runFileCommand, type FileChrome } from '../xlsx/editor-files';
import { compatibilityNotes } from '../xlsx/backstage';
import { defineXlsxEditor } from '../xlsx/index';

type Editor = HTMLElementTagNameMap['docx-editor' | 'xlsx-editor'];
const tools = Object.values(automationTools).flat();

afterEach(() => {
	document.body.replaceChildren();
	for (const product of ['docx', 'xlsx'])
		localStorage.removeItem(`ooxml.${product}.recoveryOptions`);
	vi.restoreAllMocks();
});

const letter = (): DocumentModel => ({
	...createDocument(),
	blocks: [
		{ type: 'paragraph', id: 'p1', runs: [{ text: 'Dear reader' }] },
		{ type: 'paragraph', id: 'p2', runs: [{ text: 'Second' }] },
	],
});

async function book(): Promise<Uint8Array> {
	const workbook = createWorkbook();
	const session = createEditSession(workbook);
	session.setCellInput(0, 0, 0, 'Budget');
	session.addSheet('Other');
	return saveXlsx(workbook);
}

const products = {
	docx: {
		bytes: () => saveDocx(letter()),
		create() {
			registerDocxEditor();
			const editor = document.createElement('docx-editor');
			const { core } = editor as unknown as { core: WordCore };
			const view = () => (editor as unknown as { view: EditorView }).view;
			return {
				editor,
				core,
				canUndo: () => undefined as boolean | undefined,
				type: () => view().dispatch(view().state.tr.insertText('typed ', 1)),
				content: () => view().state.doc.textContent,
				save: () => core.shell.chrome!.run('save'),
				saveAs: (name: string) => core.shell.chrome!.run('saveAs', name),
				saveState: () => Reflect.get(core.shell.chrome!, 'state') as string,
			};
		},
		tool: 'docx_set_run_text',
		params: (id?: string) => ({ paragraphId: id, runIndex: 0, text: 'Assistant text' }),
		changeEvent: 'document-change',
		loadEvent: 'document-load',
	},
	xlsx: {
		bytes: book,
		create() {
			defineXlsxEditor();
			const editor = document.createElement('xlsx-editor');
			const { core } = editor as unknown as { core: ExcelCore };
			const chrome = () => (editor as unknown as { chrome: FileChrome }).chrome;
			let state = 'saved';
			return {
				editor,
				core,
				canUndo: () => editor.canUndo() as boolean | undefined,
				type: () => void core.session!.setCellInput(0, 3, 3, 'typed '),
				content: () =>
					[0, 3]
						.map((at) => String(editor.workbook?.sheets[0]?.rows.get(at)?.get(at)?.value ?? ''))
						.join('|'),
				save: () => core.commands.run('file.save'),
				saveAs: (name: string) => {
					const spy = vi.spyOn(chrome(), 'setSaveState');
					spy.mockImplementation((next) => void (state = next));
					return runFileCommand(core, 'saveAs', name, { chrome: chrome() });
				},
				saveState: () => state,
			};
		},
		tool: 'xlsx_set_cells',
		params: () => ({ sheetIndex: 0, cells: [{ address: 'A1', input: 'Assistant text' }] }),
		changeEvent: 'workbook-change',
		loadEvent: 'workbook-load',
	},
};

for (const [format, product] of Object.entries(products) as [
	keyof typeof products,
	(typeof products)['docx'] | (typeof products)['xlsx'],
][]) {
	const name = `Plan.${format}`;
	const mount = (storage?: DocumentStorage) => {
		const state = product.create();
		if (storage) state.editor.storage = storage;
		document.body.append(state.editor);
		return state;
	};
	const assistant = (editor: Editor) => {
		const host = createLiveToolHost(tools);
		host.register('doc', liveEditorFromElement(format, editor));
		return async () => {
			// As an assistant does: the paragraph's id as the saved file gives it.
			const saved = format === 'docx' ? await loadDocx(await editor.saveBytes()) : undefined;
			const paragraph = saved?.model.blocks[0] as { id: string } | undefined;
			return host.call(product.tool, { target: 'doc', params: product.params(paragraph?.id) });
		};
	};
	/** Types the events the element fires from now on. */
	const record = (editor: HTMLElement) => {
		const events: string[] = [];
		for (const type of ['dirty-change', product.changeEvent, product.loadEvent])
			editor.addEventListener(type, (event) => {
				const detail = (event as CustomEvent<boolean | { dirty: boolean }>).detail;
				const dirty = typeof detail === 'boolean' ? detail : detail.dirty;
				events.push(type === 'dirty-change' ? `dirty ${dirty}` : type);
			});
		return events;
	};

	describe(`an approved edit in <${format}-editor>`, () => {
		it('leaves a clean document with unsaved changes', async () => {
			const { editor, content } = mount();
			await editor.load(await product.bytes(), name);
			expect(editor.dirty).toBe(false);
			const events = record(editor);
			expect((await assistant(editor)()).changed).toBe(true);
			expect(content()).toContain('Assistant text');
			expect(editor.dirty).toBe(true);
			expect(editor.fileName).toBe(name);
			expect(events).toEqual(['dirty true', product.changeEvent]);
		});

		it('keeps earlier typing unsaved, without reporting it saved in between', async () => {
			const { editor, type, content, canUndo } = mount();
			await editor.load(await product.bytes(), name);
			type();
			const events = record(editor);
			await assistant(editor)();
			expect(content()).toContain('Assistant text');
			expect(editor.dirty).toBe(true);
			expect(events).toEqual([product.changeEvent]);
			// The history was made against the package that was replaced.
			expect(canUndo() ?? false).toBe(false);
			type();
			expect(content()).toContain('typed ');
		});

		it('saves a cloud file back to its own storage', async () => {
			const general = { save: vi.fn(async () => undefined) };
			const own = { save: vi.fn(async () => undefined) };
			const { editor, save } = mount(general);
			const file: CloudOpenedFile = {
				entry: { id: 'd!1', name, type: 'file', kind: format },
				kind: format,
				fileName: name,
				bytes: await product.bytes(),
				canEdit: true,
				storage: own,
			};
			await editor.openCloudFile(file);
			await assistant(editor)();
			await save();
			await vi.waitFor(() => expect(own.save).toHaveBeenCalledTimes(1));
			expect(own.save.mock.calls[0]).toEqual([
				expect.any(Uint8Array),
				expect.objectContaining({ fileName: name, reason: 'save' }),
			]);
			expect(general.save).not.toHaveBeenCalled();
			await vi.waitFor(() => expect(editor.dirty).toBe(false));
		});

		it('lets a save already under way finish for the same file', async () => {
			const target = `Plan v2.${format}`;
			const stored = { fileName: `Stored.${format}` };
			const pending: ((result: { fileName: string }) => void)[] = [];
			const save = vi.fn(
				() => new Promise<{ fileName: string }>((resolve) => void pending.push(resolve)),
			);
			const { editor, saveAs, saveState, save: again } = mount({ save });
			await editor.load(await product.bytes(), name);
			const saving = saveAs(target);
			await vi.waitFor(() => expect(pending).toHaveLength(1));
			expect((await assistant(editor)()).changed).toBe(true);
			pending[0]!(stored);
			await saving;
			// The file is the one the storage now has; the edit came too late to be in it.
			expect(editor.fileName).toBe(stored.fileName);
			expect(editor.dirty).toBe(true);
			expect(saveState()).toBe('dirty');

			const second = again();
			await vi.waitFor(() => expect(pending).toHaveLength(2));
			expect(save.mock.lastCall).toEqual([
				expect.any(Uint8Array),
				expect.objectContaining({ fileName: stored.fileName, reason: 'save' }),
			]);
			// An edit that cannot be shown takes nothing from the save.
			await expect(editor.replaceContent(new TextEncoder().encode('PK\x03\x04'))).rejects.toThrow();
			pending[1]!(stored);
			await second;
			await vi.waitFor(() => expect(editor.dirty).toBe(false));

			// Another file is another file: a save that ends after it opened does not rename it.
			const late = saveAs(target);
			await vi.waitFor(() => expect(pending).toHaveLength(3));
			await editor.load(await product.bytes(), `Next.${format}`);
			pending[2]!(stored);
			await late;
			expect(editor.fileName).toBe(`Next.${format}`);
		});

		it('keeps a read-only cloud file locked against the change', async () => {
			const { editor } = mount();
			await editor.openCloudFile({
				entry: { id: 'd!1', name, type: 'file', kind: format },
				kind: format,
				fileName: name,
				bytes: await product.bytes(),
				canEdit: false,
				storage: { save: async () => undefined },
			});
			await expect(editor.replaceContent(await product.bytes())).rejects.toThrow('read-only');
			expect(editor.readOnly).toBe(true);
			expect(editor.dirty).toBe(false);
		});

		it('writes its recovery copy under the file it came from', async () => {
			localStorage.setItem(
				`ooxml.${format}.recoveryOptions`,
				JSON.stringify({ autoRecover: true, autoRecoverMinutes: 10 }),
			);
			let kept: DocumentRecoveryEntry | undefined;
			const storage: DocumentStorage = {
				save: async () => undefined,
				readRecovery: async () => kept,
				writeRecovery: async (entry) => void (kept = entry),
				clearRecovery: async () => void (kept = undefined),
			};
			const original = await product.bytes();
			const first = mount(storage);
			await first.editor.load(original, name);
			await assistant(first.editor)();
			vi.spyOn(document, 'visibilityState', 'get').mockReturnValue('hidden');
			document.dispatchEvent(new Event('visibilitychange'));
			await vi.waitFor(() => expect(kept?.id).toBe(name));
			first.editor.remove();
			vi.restoreAllMocks();

			// After a crash the host opens the stored file, which never got the edit.
			const second = mount(storage);
			await second.editor.load(original, name);
			const root = second.editor.shadowRoot!;
			await vi.waitFor(() => expect(root.querySelector('.recover-dialog[open]')).not.toBeNull());
			expect(second.content()).not.toContain('Assistant text');
			root
				.querySelector('[command="recover-restore"]')!
				.dispatchEvent(new CustomEvent('office-command'));
			await vi.waitFor(() => expect(second.content()).toContain('Assistant text'));
			second.editor.markClean();
			await vi.waitFor(() => expect(kept).toBeUndefined());
		});

		it('is refused over typing, a close or another file that came while it was read', async () => {
			const { editor, type, content } = mount();
			const bytes = await product.bytes();
			await editor.load(bytes, name);
			const errors = vi.fn();
			editor.addEventListener('document-error', errors);
			editor.addEventListener('workbook-error', errors);
			const typed = editor.replaceContent(bytes);
			type();
			await expect(typed).rejects.toThrow('changed while');
			expect(content()).toContain('typed ');
			expect(editor.loading).toBe(false);

			const superseded = editor.replaceContent(bytes);
			const opening = editor.load(bytes, `Next.${format}`);
			await expect(superseded).rejects.toThrow();
			await opening;
			expect(editor.fileName).toBe(`Next.${format}`);
			expect(editor.dirty).toBe(false);

			const closed = editor.replaceContent(bytes);
			editor.remove();
			await expect(closed).rejects.toThrow('no longer open');
			expect(editor.dirty).toBe(false);
			expect(errors).not.toHaveBeenCalled();
		});

		it('is refused while a room owns the content', async () => {
			const { editor } = mount();
			await editor.load(await product.bytes(), name);
			const { core } = editor as unknown as { core: WordCore | ExcelCore };
			const room = 'room' in core ? core.room : core.collab;
			vi.spyOn(room, 'busy', 'get').mockReturnValue(true);
			await expect(editor.replaceContent(await product.bytes())).rejects.toThrow('room');
			expect(editor.dirty).toBe(false);
		});
	});
}

describe('what else an approved edit keeps', () => {
	it('Word keeps the selection and scroll position', async () => {
		const { editor, core } = products.docx.create();
		document.body.append(editor);
		await editor.load(await products.docx.bytes(), 'Plan.docx');
		const { view } = editor as unknown as { view: EditorView };
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 16, 19)));
		core.shell.canvas!.scrollTop = 120;
		await editor.replaceContent(await products.docx.bytes());
		expect(editor.getTextSelection()).toEqual({ from: 16, to: 19 });
		expect(core.shell.canvas!.scrollTop).toBe(120);
	});

	it('Word and Excel still save a converted original as a copy', async () => {
		const word = products.docx.create().editor;
		const excel = products.xlsx.create().editor;
		document.body.append(word, excel);
		await word.load(new TextEncoder().encode('{\\rtf1 Hello}'), 'Letter.rtf');
		expect(word.requiresConversionCopy).toBe(true);
		await word.replaceContent(await products.docx.bytes());
		expect(word.requiresConversionCopy).toBe(true);
		await excel.load(new TextEncoder().encode('a,b\n1,2\n'), 'data.csv');
		expect(excel.requiresConversionCopy).toBe(true);
		await excel.replaceContent(await excel.saveBytes());
		expect(excel.requiresConversionCopy).toBe(true);
		expect(excel.fileName).toBe('data.csv');
	});

	it('Word still lists what the original lost when it was opened', async () => {
		const word = products.docx.create();
		document.body.append(word.editor);
		await word.editor.load(await products.docx.bytes(), 'Plan.docx');
		word.core.model.warnings.push('Not read from the file.');
		const listed = [...word.core.model.warnings];
		await word.editor.replaceContent(await products.docx.bytes());
		expect(word.core.model.warnings).toEqual(listed);
	});

	it('Excel still asks before saving over an .ods that had more than it could open', async () => {
		const zip = await JSZip.loadAsync(await saveWorkbook(createWorkbook(), 'ods'));
		zip.file('Object 1/content.xml', '<x/>');
		const { editor, core, save } = products.xlsx.create();
		const stored = vi.fn(async (_bytes: Uint8Array, _meta: DocumentSaveMeta) => undefined);
		editor.storage = { save: stored };
		document.body.append(editor);
		await editor.load(await zip.generateAsync({ type: 'uint8array' }), 'Budget.ods');
		const lost = 'Embedded objects are not retained on save.';
		// Twice: the second edit is made to a copy that was itself read from an Excel package.
		for (let edit = 0; edit < 2; edit++) await editor.replaceContent(await editor.saveBytes());
		expect(editor.workbook!.warnings).toEqual([lost]);
		expect(compatibilityNotes(editor.workbook!, (text) => text)).toContain(lost);

		for (const button of ['cancel', 'confirm']) {
			await save();
			const root = editor.shadowRoot!;
			await vi.waitFor(() =>
				expect(root.querySelector('office-ui-message-dialog')?.shadowRoot?.textContent).toContain(
					'cannot be preserved in .ods',
				),
			);
			root
				.querySelector('office-ui-message-dialog')!
				.shadowRoot!.querySelector<HTMLButtonElement>(`button.${button}`)!
				.click();
			await vi.waitFor(() => expect(isSaving(core)).toBe(false));
			expect(stored).toHaveBeenCalledTimes(button === 'cancel' ? 0 : 1);
		}
		const [bytes, meta] = stored.mock.calls[0]!;
		expect((await loadWorkbook(bytes)).format).toBe('ods');
		expect(meta).toMatchObject({ reason: 'saveAs', keepOriginal: true });
		expect(meta.fileName).not.toBe('Budget.ods');
		expect(editor.fileName).toBe('Budget.ods');
		expect(editor.dirty).toBe(true);
	});

	it('Word saves over neither a signed original nor, unprotected, an encrypted one', async () => {
		const { editor, core } = products.docx.create();
		document.body.append(editor);
		await editor.load(await products.docx.bytes(), 'Plan.docx');
		vi.spyOn(core, 'requiresSignatureCopy', 'get').mockReturnValueOnce(true);
		await editor.replaceContent(await products.docx.bytes());
		expect(editor.requiresRecoveryCopy).toBe(true);
		await editor.load(await products.docx.bytes(), 'Plan.docx');
		expect(editor.requiresRecoveryCopy).toBe(false);

		const encrypt = vi.fn(async (plain: Uint8Array) => plain);
		core.loaded!.encryptedSource = true;
		protectCopies(core.loaded!, encrypt);
		await editor.replaceContent(await products.docx.bytes());
		await editor.saveBytes();
		expect(encrypt).toHaveBeenCalledOnce();
	});

	it('Excel keeps the sheet, selection, scroll position and password', async () => {
		const { editor, core } = products.xlsx.create();
		document.body.append(editor);
		await editor.load(await book(), 'Plan.xlsx');
		editor.setActiveSheet(1);
		editor.select('C40:D41');
		core.savePassword = 'secret';
		const scroller = editor.shadowRoot!.querySelector<HTMLElement>('.xg-scroller')!;
		scroller.scrollTop = 300;
		// The edited copy was written with the first sheet active.
		await editor.replaceContent(await book());
		expect(core.activeSheet).toBe(1);
		expect(editor.getSelection()).toBe('C40:D41');
		expect(scroller.scrollTop).toBe(300);
		expect(core.savePassword).toBe('secret');

		// The edit took the sheet away: the one shown instead starts at its top.
		const workbook = createWorkbook();
		createEditSession(workbook).setCellInput(0, 0, 0, 'Only');
		await editor.replaceContent(await saveXlsx(workbook));
		expect(core.activeSheet).toBe(0);
		expect(scroller.scrollTop).toBe(0);
	});
});
