// The mounted editor under "Limit formatting to a selection of styles", for its tests.
import { TextSelection } from 'prosemirror-state';
import type { Node } from 'prosemirror-model';
import { EditorView } from 'prosemirror-view';
import { afterEach, beforeAll, expect, vi } from 'vitest';
import { createDocument, type Block, type DocumentModel, type TextRun } from 'ooxml-core/docx';
import type { EditorCore } from '../editor-core';
import { registerDocxEditor, type DocxEditorElement } from '../index';

/**
 * Call once in a test file that mounts these editors. Not done on import: files that share a worker
 * share this module, and only the first one would get the set-up.
 */
export function setUpLimitedEditors(): void {
	registerDocxEditor();
	afterEach(() => document.body.replaceChildren());
	beforeAll(() => {
		// jsdom has neither, and ProseMirror's paste and focus ask for them.
		vi.stubGlobal('ClipboardEvent', globalThis.ClipboardEvent ?? class extends Event {});
		// Defined, not assigned: a file before this one can have left a read-only stub.
		Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
		vi.spyOn(EditorView.prototype, 'focus').mockImplementation(() => {});
		return () => {
			vi.unstubAllGlobals();
			vi.restoreAllMocks();
			delete (document as unknown as { execCommand?: unknown }).execCommand;
		};
	});
}
export const LIMITED = { edit: 'none', enforced: true, formatting: true } as const;
export const REASON = 'Editing is restricted by document protection';
export const coreOf = (editor: DocxEditorElement) => (editor as unknown as { core: EditorCore }).core;
export const viewOf = (editor: DocxEditorElement) => coreOf(editor).view!;

export const p = (id: string, runs: TextRun[], rest: Partial<Block> = {}): Block =>
	({ type: 'paragraph', id, runs, ...rest }) as Block;
/** "plain **bold** tail", a centred paragraph and a list item. */
export const mixed = (): Block[] => [
	p('a', [{ text: 'plain ' }, { text: 'bold', bold: true }, { text: ' tail' }]),
	p('b', [{ text: 'centre' }], { align: 'center' } as Partial<Block>),
	p('c', [{ text: 'item' }], { numbering: { numId: 1, level: 0 } } as Partial<Block>),
];
export function mount(blocks = mixed(), rest: Partial<DocumentModel> = {}, limited = true) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editor.documentModel = {
		...createDocument(),
		blocks,
		...(limited && { protection: LIMITED }),
		...rest,
	};
	return editor;
}
/** The document's text with its marks and paragraph formatting, without ids and dates. */
export function shown(doc: Node): string {
	const parts: string[] = [];
	doc.descendants((node) => {
		if (node.isInline)
			parts.push(`${node.text ?? node.type.name}[${node.marks.map((mark) => mark.type.name)}]`);
		else if (node.type.name === 'paragraph') {
			const { align, numId, ilvl, style, markRevision } = node.attrs;
			parts.push(`¶${JSON.stringify([align, numId, ilvl, style, markRevision?.kind ?? null])}`);
		} else parts.push(node.type.name);
	});
	return parts.join(' ');
}
export function select(view: EditorView, from: number, to = from) {
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));
}
/** The position of `text` in the document. */
export function find(view: EditorView, text: string): number {
	let found = -1;
	view.state.doc.descendants((node, pos) => {
		const at = node.text?.indexOf(text) ?? -1;
		if (found < 0 && at >= 0) found = pos + at;
	});
	expect(found).toBeGreaterThan(-1);
	return found;
}
export function key(view: EditorView, name: string, init: KeyboardEventInit = {}) {
	const event = new KeyboardEvent('keydown', { key: name, cancelable: true, ...init });
	return Boolean(view.someProp('handleKeyDown', (handle) => handle(view, event)));
}
export function type(view: EditorView, text: string) {
	for (const char of text) {
		const { from, to } = view.state.selection;
		const insert = () => view.state.tr.insertText(char, from, to);
		if (!view.someProp('handleTextInput', (handle) => handle(view, from, to, char, insert)))
			view.dispatch(insert());
	}
}
export const notices = (editor: DocxEditorElement) =>
	[...editor.shadowRoot!.querySelectorAll('.dve-protection-notice')].map((el) => el.textContent);

