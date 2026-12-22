// A text box with more in it than plain lines (pictures, tables, formatted runs) is edited where it
// stands, as a header or a note is: a double-click opens its blocks in the in-place editor, so a
// picture in it can be selected and the ribbon acts on it. Its text is stored in the drawing's node,
// so each edit is an edit of the document around it. `text-box-story-open.ts` opens the editor, and
// is loaded with the first box.
import type { TextBoxContent } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { PartsController } from './parts-controller';
import { selectedFloat, shapeSpecOf } from './print-float-locate';

const TEXT_BOX_EDITOR_CLASS = 'dve-text-box-editor';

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

/**
 * Opens the selected text box on a double-click, on the pages and on the continuous surface. Attach
 * it before the pages' own gestures: it takes the double-click from them.
 */
export function attachTextBoxStories(host: TextBoxStoryHost): () => void {
	const controller = new AbortController();
	const open = (event: MouseEvent) => {
		const { target } = event;
		if (!(target instanceof Element)) return;
		if (target.closest(`.${TEXT_BOX_EDITOR_CLASS}`)) {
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
		const { node } = selection;
		void import('./text-box-story-open').then(
			({ openTextBoxStory }) => {
				// The document may have changed while the editor was loaded for the first time.
				const now = view.isDestroyed ? undefined : view.state.selection;
				if (controller.signal.aborted || !drawn.isConnected) return;
				if (now instanceof NodeSelection && now.node === node)
					openTextBoxStory(host, view, {
						node,
						pos: now.from,
						content,
						drawn,
						className: TEXT_BOX_EDITOR_CLASS,
					});
			},
			() => undefined,
		);
	};
	for (const surface of [host.pages, host.paper])
		surface.addEventListener('dblclick', open, { capture: true, signal: controller.signal });
	return () => {
		controller.abort();
	};
}
