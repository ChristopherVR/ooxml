// Opens a text box in the in-place editor and stores each edit in its drawing. Loaded with the first
// box opened (`text-box-story.ts`), or when a command changes the pictures of every box.
import { createDocument, type Block, type TextBoxContent } from 'ooxml-core/docx';
import { textBoxOf, trackChangesPluginKey } from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection, type EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core';
import { modelToDoc } from './model-adapter';
import {
	editableTextBox,
	TEXT_BOX_EDITOR_CLASS,
	textBoxStoryHost,
	type TextBoxStoryHost,
} from './text-box-story';

const linesOf = (blocks: readonly Block[]): string[] =>
	blocks.flatMap((block) =>
		block.type === 'paragraph'
			? [block.runs.map((run) => run.text).join('')]
			: block.rows.flatMap((row) => row.flatMap((cell) => linesOf(cell.paragraphs))),
	);

const docs = new WeakMap<ProseMirrorNode, ProseMirrorNode | null>();

/** The document of a text box, with the positions its in-place editor has. */
export function textBoxDoc(node: ProseMirrorNode): ProseMirrorNode | undefined {
	let doc = docs.get(node);
	if (doc === undefined) {
		doc = null;
		try {
			const blocks = textBoxOf(node.attrs.textBoxContent)?.blocks;
			if (blocks) doc = modelToDoc({ ...createDocument(), blocks });
		} catch {
			// Content a co-author's editor wrote in a form this one cannot show.
		}
		docs.set(node, doc);
	}
	return doc ?? undefined;
}

/** The attributes of a text box's node once it holds `blocks`. */
export function textBoxStoryAttrs(node: ProseMirrorNode, blocks: readonly Block[]) {
	return {
		...node.attrs,
		textBoxContent: JSON.stringify({ ...textBoxOf(node.attrs.textBoxContent), blocks }),
		...(node.attrs.textBoxText && { textBoxText: JSON.stringify(linesOf(blocks)) }),
	};
}

/** Where `node` is now: at `pos`, or where an edit around it moved it. */
function positionOf(state: EditorState, node: ProseMirrorNode, pos: number): number | undefined {
	if (state.doc.nodeAt(pos) === node) return pos;
	const found: number[] = [];
	state.doc.descendants((child, at) => {
		if (child === node) found.push(at);
	});
	return found.length === 1 ? found[0] : undefined;
}

/** The editor's frame over the box, inset and anchored as the box's own text is. */
function frameOver(content: TextBoxContent, className: string): HTMLElement {
	const frame = document.createElement('div');
	frame.className = `dve-text-box-content ${className}`;
	const inset = (emu: number | undefined, usual: number) => `${(emu ?? usual) / 9525}px`;
	frame.style.padding = [
		inset(content.insetTopEmu, 45720),
		inset(content.insetRightEmu, 91440),
		inset(content.insetBottomEmu, 45720),
		inset(content.insetLeftEmu, 91440),
	].join(' ');
	frame.style.justifyContent =
		content.anchor === 'ctr' ? 'center' : content.anchor === 'b' ? 'flex-end' : 'flex-start';
	return frame;
}

/** The text box to open: its node and place, what it holds and where it is drawn. */
export interface OpenedTextBox {
	node: ProseMirrorNode;
	pos: number;
	content: TextBoxContent;
	/** The element it is drawn in now: closing a story on a page draws the pages again. */
	locate(): HTMLElement | undefined;
	/** The class that marks the editor for the double-click listener. */
	className: string;
}

export function openTextBoxStory(
	host: TextBoxStoryHost,
	view: EditorView,
	box: OpenedTextBox,
): void {
	const { content } = box;
	const { parts } = host;
	const shown = box.locate();
	// Open already: a second double-click while this module was loading.
	if (!view.editable || !shown || shown.dataset.textBoxEditing !== undefined) return;
	parts.closeOpenStory(false);
	const drawn = box.locate();
	if (!drawn) return;
	const print = host.printActive();
	const page = Number(drawn.closest<HTMLElement>('.dve-print-page')?.dataset.pageIndex);
	if (print) host.holdLayout(true, Number.isFinite(page) ? page : undefined);
	const frame = frameOver(content, box.className);
	// The page's and the document's own pointer gestures stop at the editor.
	for (const type of ['pointerdown', 'mousedown', 'click'])
		frame.addEventListener(type, (inner) => inner.stopPropagation());
	drawn.dataset.textBoxEditing = '';
	drawn.append(frame);
	let node = box.node;
	let pos = box.pos;
	/** Whether the document took the box's new blocks. */
	const store = (blocks: Block[]): boolean => {
		const at = view.isDestroyed ? undefined : positionOf(view.state, node, pos);
		if (at === undefined || !view.editable) return false;
		const tr = view.state.tr.setNodeMarkup(at, undefined, textBoxStoryAttrs(node, blocks));
		// The box's own editor records the revisions; the box itself is not replaced.
		tr.setMeta(trackChangesPluginKey, { tracked: true });
		view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, at)));
		const written = view.state.doc.nodeAt(at);
		if (!written || written === node) return false;
		node = written;
		pos = at;
		return true;
	};
	// Typing in the box is an undo step of its own.
	const edge = () => {
		if (!view.isDestroyed) view.dispatch(closeHistory(view.state.tr));
		host.refreshControls();
	};
	parts.openStory(
		frame,
		content.blocks,
		(blocks) => {
			// Closed after ProseMirror has finished the transaction that was refused, so nothing is
			// typed that is not kept.
			if (!store(blocks)) queueMicrotask(() => parts.closeOpenStory(false));
		},
		{
			opened: edge,
			closed() {
				edge();
				frame.remove();
				delete drawn.dataset.textBoxEditing;
				if (print) host.holdLayout(false);
			},
		},
	);
}

/**
 * Selects the text box at `pos` of the body and opens it on the continuous surface, where Find opens
 * the other stories. Returns its editor; undefined for a box that is not edited in place.
 */
export function showTextBox(core: EditorCore, pos: number): EditorView | undefined {
	const { view } = core;
	const node = view?.state.doc.nodeAt(pos);
	if (!view || !node) return undefined;
	core.parts.closeOpenStory(false);
	if (core.pages.viewMode === 'print') core.pages.setViewMode('draft');
	view.dispatch(
		view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)).scrollIntoView(),
	);
	view.focus();
	const host = textBoxStoryHost(core);
	const content = editableTextBox(node);
	if (!host || !content) return undefined;
	openTextBoxStory(host, view, {
		node,
		pos,
		content,
		className: TEXT_BOX_EDITOR_CLASS,
		locate: () => {
			const dom = view.isDestroyed ? null : view.nodeDOM(pos);
			return dom instanceof HTMLElement ? dom : undefined;
		},
	});
	return core.parts.activeView();
}
