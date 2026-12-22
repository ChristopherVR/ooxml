// @vitest-environment jsdom
// Markup that saving copies as it is, in a document that two people of a step session share.
import {
	createCollabSession,
	createMemoryHub,
	DRAWINGS_AS_TEXT_MESSAGE,
	LEFT_OUT_MESSAGE,
	transportProvider,
} from 'ooxml-core/collab';
import { createDocument, loadDocx, type Comment, type DocumentModel } from 'ooxml-core/docx';
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import type { OfficeUiMessageBar } from '../notices/message-bar';
import { currentModel } from './current-model';
import type { EditorCore } from './editor-core';
import { saveEditorModel } from './editor-save';
import { createCollaborationAuthority, DocxEditorElement } from './index';
import { reportLeftOut } from './left-out-notice';
import { openLabels } from './mailings/stationery';

// ProseMirror's focus() calls execCommand, which jsdom does not have.
const execCommand = Object.getOwnPropertyDescriptor(document, 'execCommand');
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
});
afterAll(() => {
	if (execCommand) Object.defineProperty(document, 'execCommand', execCommand);
	else Reflect.deleteProperty(document, 'execCommand');
});

const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
});
const viewOf = (editor: DocxEditorElement) =>
	(editor as unknown as { core: EditorCore }).core.view!;
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const comment = (id: string): Comment => ({
	id,
	author: 'Ada',
	text: id,
	contentXml: `<w:comment xmlns:w="${W}"><w:p><w:r><w:t>${id} markup</w:t></w:r></w:p></w:comment>`,
});

function mount(comments: Comment[]): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	editor.documentModel = { ...createDocument(), comments };
	return editor;
}

const threads = JSON.stringify([comment('own'), comment('new')]);
const checked = [comment('own'), { id: 'new', author: 'Ada', text: 'new' }];

/** An editor that got the comment `new` from a co-author, whose session has ended. */
function shared(onChange?: (model: DocumentModel) => void): DocxEditorElement {
	const [a, b] = [mount([comment('own')]), mount([comment('own')])];
	const authority = createCollaborationAuthority(a.documentModel!, { sessionId: 's' });
	a.startCollaboration({ sessionId: 's', clientId: 'a' });
	b.startCollaboration({ sessionId: 's', clientId: 'b' });
	if (onChange) b.addEventListener('document-change', (event) => onChange(event.detail));
	viewOf(a).dispatch(viewOf(a).state.tr.setDocAttribute('commentThreads', threads));
	const result = authority.submit(a.getPendingCollaboration()!);
	if (result.status === 'rejected') throw new Error(result.reason);
	for (const editor of [a, b]) editor.receiveCollaboration(result.batch);
	b.stopCollaboration();
	return b;
}

describe('markup of a comment in a shared document', () => {
	it('leaves the editor only as the own document had it, and stays in the shared one', () => {
		const b = shared();
		expect(b.documentModel!.comments).toEqual(checked);
		expect(b.documentModel).toBe(b.documentModel);
		expect(viewOf(b).state.doc.attrs.commentThreads).toBe(threads);
	});

	it('is not in the model of document-change, nor back in the document it is assigned to', () => {
		const models: DocumentModel[] = [];
		const editor = shared((model) => models.push(model));
		expect(models.length).toBeGreaterThan(0);
		expect(models.at(-1)!.comments).toEqual(checked);
		editor.documentModel = models.at(-1)!;
		expect(editor.documentModel!.comments).toEqual(checked);
	});

	it('is kept in a model the host applies after the session', () => {
		const editor = shared();
		const comments = [comment('own'), comment('host')];
		editor.applyDocumentModel({ ...editor.documentModel!, comments });
		expect(editor.documentModel!.comments).toEqual(comments);
	});

	it('is kept in the comments the host gives a room it creates', () => {
		const editor = mount([comment('own')]);
		const hub = createMemoryHub();
		// A room counts as synchronized once another person is in it.
		const [session, other] = ['Ada', 'Bob'].map((name) =>
			createCollabSession({
				roomId: 'comments',
				provider: transportProvider({ transport: hub.createTransport('comments') }),
				user: { name },
				heartbeatMs: 0,
				teardown: false,
			}),
		);
		// The room lists comments by their id.
		const comments = [comment('host'), comment('own')];
		editor.startYjsCollaboration(session!, {
			documentId: 'source',
			initializeIfEmpty: true,
			initialComments: comments,
		});
		editor.stopCollaboration(true);
		session!.destroy();
		other!.destroy();
		expect(editor.documentModel!.comments).toEqual(comments);
	});

	it('is not in the labels document opened from it', async () => {
		const editor = shared();
		const { core } = editor as unknown as { core: EditorCore };
		const files: Uint8Array[] = [];
		editor.addEventListener('file-command', (event) => {
			event.preventDefault();
			if (event.detail.command === 'openMergedDocument') files.push(event.detail.bytes);
		});
		await openLabels(core, core.model, () => true);
		const { model } = await loadDocx(files[0]!);
		expect(model.comments!.map(({ text }) => text)).toEqual(['own markup', 'new']);
	});

	it('tells the user once that the text was saved instead', async () => {
		const editor = shared();
		const warnings: string[] = [];
		editor.addEventListener('document-warning', (event) => warnings.push(event.detail));
		await editor.saveBytes();
		await editor.saveBytes();
		expect(warnings).toEqual([LEFT_OUT_MESSAGE]);
	});

	const bar = (editor: DocxEditorElement) =>
		editor.shadowRoot!.querySelector<OfficeUiMessageBar>('.dve-left-out');

	it('is told in a bar that stays until it is closed or another document is shown', async () => {
		// The live region is there before its text, so that a screen reader announces it. Asked at
		// once: a save can take longer than the text waits.
		const early = shared();
		reportLeftOut((early as unknown as { core: EditorCore }).core, [LEFT_OUT_MESSAGE]);
		await bar(early)!.updateComplete;
		expect(bar(early)!.shadowRoot!.querySelector('[role=status]')!.textContent).not.toContain(
			'left out',
		);

		const editor = shared();
		await editor.saveBytes();
		const live = bar(editor)!;
		await vi.waitFor(() => expect(live.state.message).toBe(LEFT_OUT_MESSAGE));
		await live.updateComplete;
		expect(live.shadowRoot!.querySelector('[role=status]')!.textContent).toContain(
			LEFT_OUT_MESSAGE,
		);
		const focus = vi.spyOn(viewOf(editor), 'focus');
		live.shadowRoot!.querySelector<HTMLElement>('.close')!.click();
		expect(focus).toHaveBeenCalled();
		await editor.saveBytes();
		expect(bar(editor)).toBeNull();

		const next = shared();
		await next.saveBytes();
		expect(bar(next)).not.toBeNull();
		next.documentModel = createDocument();
		expect(bar(next)).toBeNull();
	});

	it('is told beside a message that is still there, each once', async () => {
		const editor = shared();
		const { core } = editor as unknown as { core: EditorCore };
		await editor.saveBytes();
		reportLeftOut(core, [DRAWINGS_AS_TEXT_MESSAGE, LEFT_OUT_MESSAGE]);
		expect(bar(editor)!.state.message).toBe(`${LEFT_OUT_MESSAGE} ${DRAWINGS_AS_TEXT_MESSAGE}`);
	});

	it('is told again when the file is saved after a copy', async () => {
		const editor = shared();
		const { core } = editor as unknown as { core: EditorCore };
		const warnings: string[] = [];
		editor.addEventListener('document-warning', (event) => warnings.push(event.detail));
		await saveEditorModel(core, currentModel(core), 'source', true);
		await saveEditorModel(core, currentModel(core), 'document');
		expect(warnings).toHaveLength(1);
		await editor.saveBytes();
		await editor.saveBytes();
		await saveEditorModel(core, currentModel(core), 'document');
		expect(warnings).toHaveLength(2);
	});

	it('is told again when storage refused the file, and after an exported copy', async () => {
		const editor = shared();
		const warnings: string[] = [];
		editor.addEventListener('document-warning', (event) => warnings.push(event.detail));
		await editor.saveBytes({ copy: true });
		expect(warnings).toHaveLength(1);
		const save = vi.fn(async (): Promise<undefined> => {
			throw new Error('offline');
		});
		editor.storage = { save };
		const { core } = editor as unknown as { core: EditorCore };
		await core.shell.chrome!.run('save');
		expect(save).toHaveBeenCalledTimes(1);
		expect(warnings).toHaveLength(2);
		save.mockImplementation(async () => undefined);
		await core.shell.chrome!.run('save');
		await core.shell.chrome!.run('save');
		expect(warnings).toHaveLength(3);
	});

	it('is left to a host that cancels the event to tell it', async () => {
		const editor = shared();
		editor.addEventListener('document-warning', (event) => event.preventDefault());
		await editor.saveBytes();
		expect(bar(editor)).toBeNull();
	});

	it('is not checked in a document that was never shared', () => {
		expect(mount([comment('own')]).documentModel!.comments).toEqual([comment('own')]);
	});
});
