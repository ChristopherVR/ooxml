import { revealRange, type DocxRevealTarget } from 'ooxml-core/docx/ui';
import type { EditorCore } from './editor-core';

/** `reveal()`: Print Layout scrolls to the target and highlights it; other views scroll to it. */
export function revealTarget(core: EditorCore, target: DocxRevealTarget): boolean {
	const view = core.view;
	if (!view || view.isDestroyed) return false;
	const range = revealRange(view.state.doc, target);
	if (!range) return false;
	if (core.pages.viewMode === 'print' && core.shell.printEditing?.reveal(range.from, range.to))
		return true;
	const { node } = view.domAtPos(range.from + 1);
	(node instanceof Element ? node : node.parentElement)?.scrollIntoView?.({ block: 'center' });
	return true;
}
