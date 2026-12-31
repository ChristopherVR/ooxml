// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { loadDocument } from 'ooxml-core/docx/load';
import type { DocumentSaveMeta } from 'ooxml-core/embedding';
import { conflictDialog, sharedFile } from '../../files/__fixtures__/shared-file';
import type { LiveStatus } from '../../files/live-document';
import { registerDocxEditor, type DocxEditorElement } from '../index';
import {
	changedBySomebody,
	coreOf,
	fileOf,
	paragraphsOf,
	placeOf,
	textsOf,
	type,
	viewOf,
} from './test-editor';

registerDocxEditor();

let statuses: LiveStatus[] = [];
beforeEach(() => {
	statuses = [];
});
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const chromeOf = (editor: DocxEditorElement) => coreOf(editor).shell.chrome!;
const titleOf = (editor: DocxEditorElement) =>
	(chromeOf(editor).titleBar.element as HTMLElement & { state: Record<string, never> }).state as {
		status?: string;
		autosave?: { enabled: boolean; stateLabel: string };
	};
const shown = (editor: DocxEditorElement) => textsOf(coreOf(editor).model);
const textsIn = async (bytes: Uint8Array) => textsOf((await loadDocument(bytes)).model);
const notice = (editor: DocxEditorElement) =>
	(
		editor.shadowRoot!.querySelector('[data-live-notice] office-ui-message-bar') as
			| (HTMLElement & { state: { message: string } })
			| null
	)?.state.message;
const soon = <T>(check: () => T | Promise<T>) =>
	vi.waitFor(check, { timeout: 12_000, interval: 50 });

async function open(...texts: string[]) {
	const file = sharedFile('Plan.docx', 'docx', await fileOf(...texts), { isLive: true });
	const save = vi.spyOn(file.opened.storage, 'save');
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.addEventListener('live-status', ({ detail }) => statuses.push(detail));
	document.body.append(editor);
	await editor.openCloudFile(file.opened);
	await soon(() => expect(file.followers()).toBe(1));
	const change = async (index: number, text: string) =>
		file.changeRemotely(
			await changedBySomebody(file.stored(), (model) => {
				paragraphsOf(model)[index]!.runs = [{ text }];
			}),
		);
	return { file, save, editor, view: viewOf(editor), change };
}

describe('live changes of a stored document', () => {
	it('shows what others store and saves the own edit by itself', async () => {
		const { file, save, editor, view, change } = await open('One', 'Two', 'Three');
		const commands = vi.fn();
		editor.addEventListener('file-command', commands);
		expect(titleOf(editor)).toMatchObject({
			status: 'Saved to OneDrive',
			autosave: { enabled: true, stateLabel: 'On' },
		});
		type(view, 'Two', ' mine');
		expect(titleOf(editor).status).toBe('Unsaved changes');
		await change(0, 'One theirs');
		await soon(() => expect(shown(editor)).toEqual(['One theirs', 'Two mine', 'Three']));
		expect(viewOf(editor)).toBe(view);
		expect(view.state.selection.from).toBe(placeOf(view, ' mine') + 5);
		await soon(() => expect(file.saves()).toBe(1));
		expect(await textsIn(file.stored())).toEqual(['One theirs', 'Two mine', 'Three']);
		await soon(() => expect(titleOf(editor).status).toBe('Saved to OneDrive'));
		expect(editor.dirty).toBe(false);
		expect((save.mock.lastCall![1] as DocumentSaveMeta).isAutomatic).toBe(true);
		expect(commands).not.toHaveBeenCalled();
		expect(editor.shadowRoot!.querySelector('.dve-live-announcer')!.textContent).toBe(
			'The document was updated with changes by others.',
		);
		expect(statuses.at(-1)).toEqual({
			state: 'live',
			connection: 'push',
			received: 1,
			waiting: false,
		});
		editor.undo();
		expect(shown(editor)).toEqual(['One theirs', 'Two', 'Three']);
		await soon(() => expect(file.saves()).toBe(2));
		expect(await textsIn(file.stored())).toEqual(['One theirs', 'Two', 'Three']);
	}, 30_000);

	it('takes a version stored while it saves, without a dialog or a notice', async () => {
		const { file, editor, view } = await open('One', 'Two', 'Three');
		type(view, 'Two', ' mine');
		const next = await changedBySomebody(file.stored(), (model) => {
			paragraphsOf(model)[2]!.runs = [{ text: 'Three theirs' }];
		});
		const { element } = coreOf(editor).live!;
		const { save } = element;
		vi.spyOn(element, 'save').mockImplementationOnce(async () => {
			const bytes = await save();
			file.changeRemotely(next);
			return bytes;
		});
		await soon(async () =>
			expect(await textsIn(file.stored())).toEqual(['One', 'Two mine', 'Three theirs']),
		);
		await soon(() => expect(shown(editor)).toEqual(['One', 'Two mine', 'Three theirs']));
		expect(editor.shadowRoot!.querySelector('office-ui-save-conflict')).toBeNull();
		expect(editor.shadowRoot!.querySelector('[data-save-notice]')).toBeNull();
		await soon(() => expect(editor.dirty).toBe(false));
		await soon(() => expect(statuses.at(-1)).toMatchObject({ state: 'live', received: 1 }));
	}, 30_000);

	it("does not show a version while the user's own save has older content", async () => {
		const { file, editor, view, change } = await open('One', 'Two');
		type(view, 'One', ' mine');
		// The bytes of the save are made; what arrives now is not in them.
		const { storage } = file.opened;
		const store = storage.save.bind(storage);
		let go = () => {};
		vi.spyOn(storage, 'save').mockImplementationOnce(async (...args) => {
			await new Promise<void>((resolve) => (go = resolve));
			return store(...args);
		});
		const saved = chromeOf(editor).run('save');
		await soon(() => expect(storage.save).toHaveBeenCalled());
		await change(1, 'Two theirs');
		await new Promise((resolve) => setTimeout(resolve, 1_500));
		expect(shown(editor)).toEqual(['One mine', 'Two']);
		go();
		await saved;
		await soon(() => expect(shown(editor)).toEqual(['One mine', 'Two theirs']));
		await soon(async () =>
			expect(await textsIn(file.stored())).toEqual(['One mine', 'Two theirs']),
		);
	}, 30_000);

	it('shows changes in a read-only document and never saves it', async () => {
		const { file, editor, change } = await open('One', 'Two');
		editor.readOnly = true;
		await change(1, 'Two theirs');
		await soon(() => expect(shown(editor)).toEqual(['One', 'Two theirs']));
		expect(editor.dirty).toBe(false);
		expect(file.saves()).toBe(0);
	}, 30_000);

	it('waits while the file is locked, says so, and saves after it', async () => {
		const { file, editor, view } = await open('One');
		file.lock(true);
		type(view, 'One', '!');
		await soon(() => expect(notice(editor)).toContain('in use in another app'));
		expect(titleOf(editor).status).toBe('Waiting to save');
		expect(editor.dirty).toBe(true);
		file.lock(false);
		await soon(() => expect(file.saves()).toBe(1));
		await soon(() => expect(notice(editor)).toBeUndefined());
		expect(await textsIn(file.stored())).toEqual(['One!']);
	}, 40_000);

	it('leaves a conflict to File > Save', async () => {
		const { file, editor, view, change } = await open('One', 'Two');
		view.dispatch(view.state.tr.insertText('Mine', 1, 4));
		await change(0, 'Theirs');
		await soon(() => expect(notice(editor)).toContain('changed the same place'));
		expect(shown(editor)).toEqual(['Mine', 'Two']);
		expect(file.saves()).toBe(0);
		void chromeOf(editor).run('save');
		(await conflictDialog(editor.shadowRoot)).choose('theirs');
		await soon(() => expect(shown(editor)).toEqual(['Theirs', 'Two']));
		await soon(() => expect(notice(editor)).toBeUndefined());
		await soon(() => expect(titleOf(editor).status).toBe('Saved to OneDrive'));
		expect(editor.dirty).toBe(false);
	}, 40_000);

	it('neither receives nor saves while it is switched off', async () => {
		const { file, editor, view, change } = await open('One', 'Two');
		chromeOf(editor).titleBar.element.dispatchEvent(new CustomEvent('office-autosave-toggle'));
		expect(titleOf(editor)).toMatchObject({ status: 'Saved', autosave: { enabled: false } });
		expect(statuses.at(-1)!.state).toBe('off');
		expect(file.followers()).toBe(0);
		type(view, 'One', ' mine');
		await change(1, 'Two theirs');
		await new Promise((resolve) => setTimeout(resolve, 2_500));
		expect(shown(editor)).toEqual(['One mine', 'Two']);
		expect(file.saves()).toBe(0);
		expect(titleOf(editor).status).toBe('Unsaved changes');
		editor.setLiveEnabled(true);
		await soon(() => expect(shown(editor)).toEqual(['One mine', 'Two theirs']));
		await soon(() => expect(file.saves()).toBe(1));
	}, 40_000);

	it('stops with the document, with File > New and with the element', async () => {
		const { file, editor } = await open('One');
		await chromeOf(editor).run('new');
		expect(file.followers()).toBe(0);
		expect(titleOf(editor).autosave).toBeUndefined();
		expect(editor.shadowRoot!.querySelector('[data-live-notice]')).toBeNull();
		await editor.openCloudFile(file.opened);
		await soon(() => expect(file.followers()).toBe(1));
		editor.remove();
		expect(file.followers()).toBe(0);
		document.body.append(editor);
		await soon(() => expect(file.followers()).toBe(1));
		await editor.load(await fileOf('Other'), 'Other.docx');
		expect(file.followers()).toBe(0);
		expect(titleOf(editor).status).toBe('Saved');
	}, 30_000);

	it('remembers being switched off before it has loaded, for that document only', async () => {
		const file = sharedFile('Plan.docx', 'docx', await fileOf('One'), { isLive: true });
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		await editor.openCloudFile(file.opened);
		editor.setLiveEnabled(false);
		await soon(() => expect(titleOf(editor).autosave).toMatchObject({ enabled: false }));
		expect(file.followers()).toBe(0);
		await editor.openCloudFile(file.opened);
		await soon(() => expect(titleOf(editor).autosave).toMatchObject({ enabled: true }));
	}, 30_000);

	it("follows the host's storage, but not for a file picked from this device", async () => {
		const file = sharedFile('Plan.docx', 'docx', await fileOf('One'), { isLive: true });
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		editor.storage = file.opened.storage;
		expect(file.followers()).toBe(0);
		await editor.load(file.stored(), 'Plan.docx');
		await soon(() => expect(file.followers()).toBe(1));
		await coreOf(editor).live!.sync();
		expect(file.followers()).toBe(1);
		const input = chromeOf(editor).fileInput;
		const picked = new File([(await fileOf('Local')).slice().buffer], 'Local.docx');
		Object.defineProperty(input, 'files', { configurable: true, value: [picked] });
		input.dispatchEvent(new Event('change'));
		await soon(() => expect(shown(editor)).toEqual(['Local']));
		await new Promise((resolve) => setTimeout(resolve, 100));
		expect(file.followers()).toBe(0);
	}, 30_000);

	it('keeps edits that a host declared saved', async () => {
		const { file, editor, view, change } = await open('One', 'Two');
		type(view, 'One', ' mine');
		editor.markClean();
		await change(1, 'Two theirs');
		await soon(() => expect(shown(editor)).toEqual(['One mine', 'Two theirs']));
		await soon(() => expect(file.saves()).toBe(1));
		expect(await textsIn(file.stored())).toEqual(['One mine', 'Two theirs']);
	}, 30_000);

	it('saves a property set in File > Info, and does not save while a page or menu is open', async () => {
		const { file, editor } = await open('One');
		chromeOf(editor).backstage.open('info');
		const field = await soon(() => {
			const found = editor.shadowRoot!.querySelector<HTMLInputElement>('.dve-backstage input');
			if (!found) throw new Error('no field');
			return found;
		});
		field.value = 'Mine';
		field.dispatchEvent(new Event('input', { bubbles: true }));
		field.dispatchEvent(new Event('change', { bubbles: true }));
		expect(editor.dirty).toBe(true);
		await new Promise((resolve) => setTimeout(resolve, 2_600));
		expect(file.saves()).toBe(0);
		chromeOf(editor).closeBackstage();
		await soon(() => expect(file.saves()).toBe(1));
		expect(Object.values((await loadDocument(file.stored())).model.properties ?? {})).toContain(
			'Mine',
		);
	}, 30_000);

	it("lets the user's own Save follow one that runs by itself", async () => {
		const { file, editor, view } = await open('One');
		const { element } = coreOf(editor).live!;
		const { save } = element;
		let go = () => {};
		vi.spyOn(element, 'save').mockImplementationOnce(async () => {
			await new Promise<void>((resolve) => (go = resolve));
			return save();
		});
		type(view, 'One', '!');
		await soon(() => expect(chromeOf(editor).saving).toBe(true));
		const asked = chromeOf(editor).run('save');
		go();
		await asked;
		expect(file.saves()).toBe(2);
		expect(editor.dirty).toBe(false);
	}, 30_000);

	it('does not announce a version with nothing new to see', async () => {
		const { file, editor } = await open('One', 'Two');
		file.changeRemotely(
			await changedBySomebody(file.stored(), (model) => {
				model.properties = { ...model.properties, keywords: 'budget' };
			}),
		);
		await soon(() => expect(coreOf(editor).model.properties?.keywords).toBe('budget'));
		await soon(() => expect(statuses.at(-1)?.state).toBe('live'));
		expect(editor.shadowRoot!.querySelector('.dve-live-announcer')?.textContent ?? '').toBe('');
	}, 30_000);
});
