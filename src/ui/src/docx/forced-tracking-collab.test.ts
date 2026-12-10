// @vitest-environment jsdom
import {
	createDocument,
	listRevisions,
	loadDocx,
	saveDocx,
	type DocumentModel,
} from 'ooxml-core/docx';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { toggleTrackChanges, toggleTrackFormatting } from 'ooxml-core/docx/ui';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { withBlankHeaderFooter } from './header-footer-commands';
import { DocxEditorElement, registerDocxEditor } from './index';
import { toggleFormat } from './toggle-commands';

registerDocxEditor();

const sessions: CollabSession[] = [];
const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration?.(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
});
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
function mount(author: string, forced: boolean): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.reviewAuthor = author;
	if (forced) editor.customization = { forceTrackChanges: true };
	document.body.append(editor);
	editors.push(editor);
	return editor;
}
/** Two peers in one room whose document has Track Changes and formatting tracking off. */
function room(annOpened: Partial<DocumentModel> = {}): [DocxEditorElement, DocxEditorElement] {
	const hub = createMemoryHub({});
	const join = (name: string) => {
		const session = createCollabSession({
			roomId: 'word',
			provider: transportProvider({ transport: hub.createTransport('word') }),
			user: { name },
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		return session;
	};
	const peers = [join('Ann'), join('Ben')] as const;
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'Agreement' }] }];
	model.trackChanges = false;
	model.trackFormatting = false;
	const ann = mount('Ann', false);
	const ben = mount('Ben', false);
	ann.documentModel = { ...structuredClone(model), ...annOpened };
	ben.documentModel = structuredClone(model);
	// Ben opens the room; Ann joins it, the room's settings as Ben's document has them.
	ben.startYjsCollaboration(peers[1], { documentId: 'source', initializeIfEmpty: true });
	ann.startYjsCollaboration(peers[0], { documentId: 'source' });
	ann.customization = { forceTrackChanges: true };
	return [ann, ben];
}
function typeAt(view: EditorView, text: string, at = 1): void {
	view.dispatch(view.state.tr.insertText(text, at));
}
function bold(view: EditorView, from: number, to: number): void {
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));
	expect(toggleFormat('bold')(view.state, view.dispatch, view)).toBe(true);
}
const kinds = (model: DocumentModel, author: string) =>
	listRevisions(model)
		.filter((entry) => entry.author === author)
		.map((entry) => entry.kind);
const trackButton = (editor: DocxEditorElement) =>
	editor.shadowRoot!.querySelector<HTMLButtonElement>('button[aria-label="Track changes"]')!;

describe('customization.forceTrackChanges in a collaboration room', () => {
	it('records text and formatting from the first edit, the room’s settings left as they are', () => {
		const [ann, ben] = room();
		const view = viewOf(ann);
		expect(view.state.doc.attrs.trackChanges).toBeFalsy();
		expect(trackButton(ann).getAttribute('aria-pressed')).toBe('true');
		expect(trackButton(ann).disabled).toBe(true);
		typeAt(view, 'New ');
		bold(view, 5, 14);
		expect(kinds(ann.documentModel!, 'Ann')).toEqual(
			expect.arrayContaining(['insert', 'formatChange']),
		);
		// The peer sees Ann's changes as revisions; its own edits follow the room's setting.
		expect(kinds(ben.documentModel!, 'Ann')).toEqual(kinds(ann.documentModel!, 'Ann'));
		typeAt(viewOf(ben), 'Ben ');
		expect(kinds(ben.documentModel!, 'Ben')).toEqual([]);
	});

	it('keeps recording when a peer turns the room’s tracking on and off again', () => {
		const [ann, ben] = room();
		const peer = viewOf(ben);
		for (const toggle of [toggleTrackChanges, toggleTrackFormatting])
			for (let step = 0; step < 2; step++)
				expect(toggle(peer.state, peer.dispatch, peer)).toBe(true);
		const view = viewOf(ann);
		expect(view.state.doc.attrs.trackChanges).toBe(false);
		expect(view.state.doc.attrs.trackFormatting).toBe(false);
		typeAt(view, 'Late ');
		bold(view, 6, 15);
		expect(kinds(ann.documentModel!, 'Ann')).toEqual(
			expect.arrayContaining(['insert', 'formatChange']),
		);
		expect(trackButton(ann).getAttribute('aria-pressed')).toBe('true');
	});
});

describe('customization.forceTrackChanges.restoreOnSave in a collaboration room', () => {
	it('saves the room’s settings, not those of the document opened before joining', async () => {
		// Ann had opened a copy saved with tracking on; the room has it off.
		const [ann] = room({ trackChanges: true, trackFormatting: true });
		ann.customization = { forceTrackChanges: { restoreOnSave: true } };
		typeAt(viewOf(ann), 'New ');
		const saved = await ann.saveBytes();
		const reopened = (await loadDocx(saved)).model;
		expect(reopened.trackChanges).toBeFalsy();
		expect(kinds(reopened, 'Ann')).toEqual(['insert']);
	});
});

describe('customization.forceTrackChanges in a header after recording was turned off remotely', () => {
	it('records typing in the header as a tracked change', async () => {
		let model = withBlankHeaderFooter(createDocument(), 'headers', () => 'h');
		model.trackChanges = false;
		model.sections![0]!.headers!.default!.blocks = [
			{ type: 'paragraph', id: 'hp', runs: [{ text: 'Header' }] },
		];
		model.blocks = [{ type: 'paragraph', id: 'b', runs: [{ text: 'Body' }] }];
		const editor = mount('Ann', true);
		await editor.load(await saveDocx(model));
		// A collaboration step (as y-sync applies a peer's change) may turn the setting off.
		const body = viewOf(editor);
		body.dispatch(body.state.tr.setDocAttribute('trackChanges', false).setMeta('y-sync$', {}));
		expect(body.state.doc.attrs.trackChanges).toBe(false);
		editor
			.shadowRoot!.querySelector<HTMLElement>('.dve-header [data-slot="default"]')!
			.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		const story = (
			editor as unknown as { core: { parts: { activeView(): EditorView } } }
		).core.parts.activeView();
		story.dispatch(story.state.tr.insertText('X', 2));
		story.dom.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		const runs = editor.documentModel!.sections![0]!.headers!.default!.blocks.flatMap((block) =>
			block.type === 'paragraph' ? block.runs : [],
		);
		expect(runs.find((run) => run.text === 'X')?.revision).toMatchObject({
			kind: 'insert',
			author: 'Ann',
		});
	});
});
