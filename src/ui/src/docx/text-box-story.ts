// A text box with more in it than plain lines (pictures, tables, formatted runs) is edited where it
// stands, as a header or a note is: a double-click opens its blocks in the in-place editor, so a
// picture in it can be selected and the ribbon acts on it. Its text is stored in the drawing's node,
// so each edit is an edit of the document around it. `text-box-story-open.ts` opens the editor, and
// is loaded with the first box.
import type { TextBoxContent } from 'ooxml-core/docx';
import { textBoxOf } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core';
import type { PartsController } from './parts-controller';
import { floatElements, selectedFloat, shapeSpecOf } from './print-float-locate';

export const TEXT_BOX_EDITOR_CLASS = 'dve-text-box-editor';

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
	const content = textBoxOf(textBoxContent);
	return content?.blocks.length && !content.wordArt && !content.textWarp && !content.link
		? content
		: undefined;
}

/** Whether `node` is WordArt with a transform, which is edited in its dialog. */
function isBentText({ attrs }: ProseMirrorNode): boolean {
	const content = textBoxOf(attrs.textBoxContent);
	return !!(content?.textWarp || content?.wordArt?.warp) && !attrs.vmlFloat && !attrs.vmlPicture;
}

export interface TextBoxStoryHost {
	/** The `.dve-print-pages` element, and the paper of the continuous surface. */
	pages: HTMLElement;
	paper: HTMLElement;
	parts: Pick<PartsController, 'openStory' | 'closeOpenStory' | 'activeView'>;
	view(): EditorView | undefined;
	refreshControls(): void;
	printActive(): boolean;
	holdLayout(held: boolean, page?: number): void;
	reportError(cause: unknown): void;
	/** Opens the dialog of the selected WordArt. */
	editWordArt(): void;
}

/** The editor's surfaces for its text boxes, once it has them. */
export function textBoxStoryHost(core: EditorCore): TextBoxStoryHost | undefined {
	const { printLayout, paper } = core.shell;
	if (!printLayout || !paper) return undefined;
	return {
		pages: printLayout.element,
		paper,
		parts: core.parts,
		view: () => core.view,
		refreshControls: () => core.refreshControls(),
		printActive: () => core.pages.viewMode === 'print',
		holdLayout: (held, page) => core.shell.printLayout?.holdLayout(held, page),
		reportError: (cause) => core.host.reportError(cause),
		editWordArt: () => void core.inserts.openWordArt(true),
	};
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
	return floatElements(host.pages, float.blockId, float.index).find(inside);
}

/**
 * Finds the box drawn in `drawn` again after a layout has redrawn its page, on the same page if it
 * is still there. Undefined when it is no longer drawn.
 */
function redrawnBox(host: TextBoxStoryHost, view: EditorView, drawn: HTMLElement) {
	const pageOf = (element: HTMLElement) =>
		element.closest<HTMLElement>('.dve-print-page')?.dataset.pageIndex;
	const { blockId, floatIndex, sourceStart } = drawn.dataset;
	const line = drawn.closest<HTMLElement>('.dve-print-line')?.dataset.blockId;
	const page = pageOf(drawn);
	return (): HTMLElement | undefined => {
		if (drawn.isConnected) return drawn;
		if (!host.printActive()) {
			const dom = view.isDestroyed ? undefined : view.nodeDOM(view.state.selection.from);
			return dom instanceof HTMLElement ? dom : undefined;
		}
		const found =
			floatIndex === undefined
				? [...host.pages.querySelectorAll<HTMLElement>('.dve-print-picture')].filter(
						(picture) =>
							picture.dataset.sourceStart === sourceStart &&
							picture.closest<HTMLElement>('.dve-print-line')?.dataset.blockId === line,
					)
				: floatElements(host.pages, blockId ?? '', Number(floatIndex));
		return found.find((element) => pageOf(element) === page) ?? found[0];
	};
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
		const again = event.type === 'mousedown';
		if (again && event.detail < 2) return;
		const story = host.parts.activeView();
		if (story?.dom.contains(target)) {
			// WordArt in an open header, footer or note. Its other boxes are not opened in place.
			const { selection } = story.state;
			if (!story.editable || !(selection instanceof NodeSelection)) return;
			if (!isBentText(selection.node) || !story.nodeDOM(selection.from)?.contains(target)) return;
			event.preventDefault();
			event.stopImmediatePropagation();
			if (!again) host.editWordArt();
			return;
		}
		if (again && host.printActive()) return;
		if (target.closest(`.${TEXT_BOX_EDITOR_CLASS}`)) {
			// Inside the open editor: a double-click there selects a word, and nothing opens.
			if (!again) event.stopImmediatePropagation();
			return;
		}
		const view = host.view();
		const selection = view?.state.selection;
		if (!view?.editable || !(selection instanceof NodeSelection)) return;
		const content = editableTextBox(selection.node);
		const bent = !content && isBentText(selection.node);
		const drawn = (content || bent) && drawnBox(host, view, event);
		if (!drawn) return;
		event.preventDefault();
		// The browser would select text at the second press, and the box would no longer be selected.
		if (again) return;
		event.stopImmediatePropagation();
		if (!content) return host.editWordArt();
		const { node } = selection;
		const locate = redrawnBox(host, view, drawn);
		void import('./text-box-story-open').then(
			({ openTextBoxStory }) => {
				// The document may have changed while the editor was loaded for the first time.
				const now = view.isDestroyed ? undefined : view.state.selection;
				if (controller.signal.aborted) return;
				if (now instanceof NodeSelection && now.node === node)
					openTextBoxStory(host, view, {
						node,
						pos: now.from,
						content,
						locate,
						className: TEXT_BOX_EDITOR_CLASS,
					});
			},
			(cause: unknown) => {
				if (!controller.signal.aborted) host.reportError(cause);
			},
		);
	};
	const options = { capture: true, signal: controller.signal };
	for (const surface of [host.pages, host.paper])
		for (const type of ['dblclick', 'mousedown'] as const)
			surface.addEventListener(type, open, options);
	return () => {
		controller.abort();
	};
}
