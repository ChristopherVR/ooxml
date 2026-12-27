// Draws the adjustment handles of a selected WordArt's transform (`word-art-handles.ts`); a drag or
// key press is one undo step.
import type { EditorView } from 'prosemirror-view';
import { textBoxOf } from 'ooxml-core/docx/ui';
import { createWordArtHandles } from '../form/word-art-handles';
import { localeOf } from './localization';
import { selectedWordArt } from './word-art-selection';

const EMU_PER_PX = 9525;

function insets(content: unknown): string {
	// A box without content has the default insets.
	const box = textBoxOf(content);
	return [
		box?.insetTopEmu ?? 45720,
		box?.insetRightEmu ?? 91440,
		box?.insetBottomEmu ?? 45720,
		box?.insetLeftEmu ?? 91440,
	]
		.map((emu) => `${emu / EMU_PER_PX}px`)
		.join(' ');
}

/**
 * Adds the handles of the selected WordArt to `overlay`, an element placed over its box. Nothing is
 * added for text without a transform, a turned box or a protected document.
 */
export function showWordArtHandles(view: EditorView, overlay: HTMLElement): void {
	// The transform names no colour or font, so the document's need not be known.
	const selected = selectedWordArt(view.state);
	const warp = selected?.style.warp;
	if (!selected || !warp || !view.editable) return;
	const { node, pos, text, style } = selected;
	const control = createWordArtHandles(document, {
		locale: localeOf(view.dom),
		onCommit: (next) => {
			if (view.isDestroyed || !view.editable || view.state.doc.nodeAt(pos) !== node) return;
			selected.apply(view, { text, style: { ...style, warp: next } });
		},
	});
	control.element.addEventListener('keydown', (event) => {
		// Undo and Redo of the document.
		if ((event.ctrlKey || event.metaKey) && /^[yz]$/i.test(event.key)) {
			event.preventDefault();
			view.someProp('handleKeyDown', (handle) => handle(view, event));
		}
	});
	control.element.style.inset = insets(node.attrs.textBoxContent);
	control.update(warp);
	overlay.replaceChildren(control.element);
	control.resumeFocus();
}
