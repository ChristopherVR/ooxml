// A text box with more in it than plain lines (pictures, tables, formatted runs) is edited where it
// stands, as a header or a note is: a double-click opens its blocks in the in-place editor, so a
// picture in it can be selected and the ribbon acts on it. Its text is stored in the drawing's node,
// so each edit is an edit of the document around it.
import type { Block, TextBoxContent } from 'ooxml-core/docx';
import { trackChangesPluginKey } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection, type EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { PartsController } from './parts-controller';
import { selectedFloat, shapeSpecOf } from './print-float-locate';

const EDITOR_CLASS = 'dve-text-box-editor';

/**
 * The blocks of a text box that is edited in place, or undefined: a plain box has its own dialog
 * and page editor, WordArt and warped text are drawn from their lines, a linked box shares its text
 * with other boxes, and a legacy VML box cannot be written back.
 */
export function editableTextBox(node: ProseMirrorNode): TextBoxContent | undefined {
	const { textBoxContent, textBoxEditable, vmlFloat, vmlPicture } = node.attrs;
	if (typeof textBoxContent !== 'string' || textBoxEditable || vmlFloat || vmlPicture)
		return undefined;
	const shape = shapeSpecOf(node);
	if (!shape || shape.legacyVml || shape.groupChildren || shape.textEditable) return undefined;
	try {
		const content = JSON.parse(textBoxContent) as TextBoxContent;
		const own = !content.wordArt && !content.textWarp && !content.link;
		return own && Array.isArray(content.blocks) && content.blocks.length ? content : undefined;
	} catch {
		return undefined;
	}
}

const linesOf = (blocks: readonly Block[]): string[] =>
	blocks.flatMap((block) =>
		block.type === 'paragraph'
			? [block.runs.map((run) => run.text).join('')]
			: block.rows.flatMap((row) => row.flatMap((cell) => linesOf(cell.paragraphs))),
	);

/** The attributes of a text box's node once it holds `blocks`. */
export function textBoxStoryAttrs(node: ProseMirrorNode, blocks: readonly Block[]) {
	const content = JSON.parse(String(node.attrs.textBoxContent)) as TextBoxContent;
	return {
		...node.attrs,
		textBoxContent: JSON.stringify({ ...content, blocks }),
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

export interface TextBoxStoryHost {
	/** The `.dve-print-pages` element, and the paper of the continuous surface. */
	pages: HTMLElement;
	paper: HTMLElement;
	parts: Pick<PartsController, 'editTextBox' | 'closeOpenStory'>;
	view(): EditorView | undefined;
	printActive(): boolean;
	holdLayout(held: boolean, page?: number): void;
}

/** The element a selected text box is drawn in, when `event` is on it. */
function drawnBox(host: TextBoxStoryHost, view: EditorView, event: MouseEvent) {
	const target = event.target as Element;
	if (!host.printActive()) {
		const dom = view.nodeDOM(view.state.selection.from);
		return dom instanceof HTMLElement && dom.contains(target) ? dom : undefined;
	}
	const float = selectedFloat(view.state);
	if (!float) return target.closest<HTMLElement>('.dve-print-picture') ?? undefined;
	const inside = (element: HTMLElement) => {
		const box = element.getBoundingClientRect();
		const { clientX: x, clientY: y } = event;
		return x >= box.left && x <= box.right && y >= box.top && y <= box.bottom;
	};
	return [...host.pages.querySelectorAll<HTMLElement>('.dve-print-float[data-block-id]')].find(
		(element) =>
			element.dataset.blockId === float.blockId &&
			element.dataset.floatIndex === String(float.index) &&
			inside(element),
	);
}

/** The editor's frame over the box, inset and anchored as the box's own text is. */
function frameOver(content: TextBoxContent): HTMLElement {
	const frame = document.createElement('div');
	frame.className = `dve-text-box-content ${EDITOR_CLASS}`;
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

/**
 * Opens the selected text box on a double-click, on the pages and on the continuous surface. Attach
 * it before the pages' own gestures: it takes the double-click from them.
 */
export function attachTextBoxStories(host: TextBoxStoryHost): () => void {
	const controller = new AbortController();
	const open = (event: MouseEvent) => {
		const { target } = event;
		if (!(target instanceof Element)) return;
		if (target.closest(`.${EDITOR_CLASS}`)) {
			// Inside the open editor: a double-click there selects a word, and nothing opens.
			event.stopImmediatePropagation();
			return;
		}
		const view = host.view();
		const selection = view?.state.selection;
		if (!view?.editable || !(selection instanceof NodeSelection)) return;
		const content = editableTextBox(selection.node);
		const drawn = content && drawnBox(host, view, event);
		if (!content || !drawn) return;
		event.preventDefault();
		event.stopImmediatePropagation();
		const print = host.printActive();
		const page = Number(drawn.closest<HTMLElement>('.dve-print-page')?.dataset.pageIndex);
		if (print) host.holdLayout(true, Number.isFinite(page) ? page : undefined);
		const frame = frameOver(content);
		// The page's and the document's own pointer gestures stop at the editor.
		for (const type of ['pointerdown', 'mousedown', 'click'])
			frame.addEventListener(type, (inner) => inner.stopPropagation());
		drawn.dataset.textBoxEditing = '';
		drawn.append(frame);
		let node = selection.node;
		let pos = selection.from;
		const opened = host.parts.editTextBox({
			container: frame,
			blocks: content.blocks,
			change(blocks) {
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
			},
			closed() {
				frame.remove();
				delete drawn.dataset.textBoxEditing;
				if (print) host.holdLayout(false);
			},
		});
		if (opened) return;
		frame.remove();
		delete drawn.dataset.textBoxEditing;
		if (print) host.holdLayout(false);
	};
	for (const surface of [host.pages, host.paper])
		surface.addEventListener('dblclick', open, { capture: true, signal: controller.signal });
	return () => {
		controller.abort();
	};
}
