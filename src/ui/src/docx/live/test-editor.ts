// Test-only: an open editor, and what somebody else does to the file it was opened from.
import type { Block, DocumentModel, Paragraph } from 'ooxml-core/docx';
import { createDocument, mergeDocxSnapshots, saveDocx } from 'ooxml-core/docx';
import { loadDocument } from 'ooxml-core/docx/load';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from '../editor-core';
import type { DocxEditorElement } from '../component';
import { showVersion, type Shown } from './show';

export const coreOf = (editor: DocxEditorElement) =>
	(editor as unknown as { core: EditorCore }).core;
export const viewOf = (editor: DocxEditorElement): EditorView => coreOf(editor).view!;

/** A whole Word file with a paragraph for each text. */
export const fileOf = (...texts: string[]): Promise<Uint8Array> =>
	saveDocx({
		...createDocument(),
		blocks: texts.map((text, index) => ({ type: 'paragraph', id: `p${index}`, runs: [{ text }] })),
	});

/** The text of each paragraph and cell paragraph. */
export function textsOf(source: { blocks: readonly Block[] }): string[] {
	return source.blocks.flatMap((block) =>
		block.type === 'paragraph'
			? [block.runs.map((run) => run.text).join('')]
			: block.rows.flatMap((row) => row.flatMap((cell) => textsOf({ blocks: cell.paragraphs }))),
	);
}
export const paragraphsOf = (model: DocumentModel): Paragraph[] =>
	model.blocks.filter((block): block is Paragraph => block.type === 'paragraph');

/** `bytes` as somebody else's application saves them after `edit`. */
export async function changedBySomebody(
	bytes: Uint8Array,
	edit: (model: DocumentModel) => void,
): Promise<Uint8Array> {
	const { model, save } = await loadDocument(bytes);
	const next = structuredClone(model);
	edit(next);
	return save(next);
}

export function placeOf(view: EditorView, text: string): number {
	let found = -1;
	view.state.doc.descendants((node, pos) => {
		const at = node.isTextblock
			? node.textBetween(0, node.content.size, '', '\u0000').indexOf(text)
			: -1;
		if (found < 0 && at >= 0) found = pos + 1 + at;
		return found < 0;
	});
	if (found < 0) throw new Error(`No "${text}" in the document.`);
	return found;
}

export function type(view: EditorView, after: string, text: string): void {
	const at = after ? placeOf(view, after) + after.length : 1;
	view.dispatch(view.state.tr.insertText(text, at));
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at + text.length)));
}

export async function openEditor(bytes: Uint8Array): Promise<DocxEditorElement> {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	await editor.load(bytes, 'Report.docx');
	return editor;
}

/** Shows `stored` in `editor`, combined with its unsaved edits when `base` says what they are of. */
export async function show(
	editor: DocxEditorElement,
	stored: Uint8Array,
	base?: Uint8Array,
): Promise<Shown> {
	const core = coreOf(editor);
	const merged = base && (await mergeDocxSnapshots(base, await editor.saveBytes(), stored));
	if (merged && !('bytes' in merged)) throw new Error(JSON.stringify(merged));
	const bytes = merged?.bytes ?? stored;
	return showVersion({
		core,
		version: { bytes, hasUnsaved: !!base },
		mine: () => editor.saveBytes(),
		read: (value) => loadDocument(value),
		check: () => undefined,
		replace: () => editor.replaceContent(bytes),
	});
}
