// Draws the adjustment handles of a selected WordArt's transform (`word-art-handles.ts`); a drag or
// key press is one undo step.
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { TextBoxContent } from 'ooxml-core/docx';
import { createWordArtHandles } from '../form/word-art-handles';
import { localeOf } from './localization';
import { selectedTextBox, updateTextBox } from './text-box-commands';

const EMU_PER_PX = 9525;

function insets(content: unknown): string {
	let box: Partial<TextBoxContent> = {};
	try {
		box = JSON.parse(String(content)) as Partial<TextBoxContent>;
	} catch {
		/* A box without content has the default insets. */
	}
	return [
		box.insetTopEmu ?? 45720,
		box.insetRightEmu ?? 91440,
		box.insetBottomEmu ?? 45720,
		box.insetLeftEmu ?? 91440,
	]
		.map((emu) => `${emu / EMU_PER_PX}px`)
		.join(' ');
}

/**
 * Adds the handles of the selected WordArt to `overlay`, an element placed over its box. Nothing is
 * added for text without a transform, a turned box or a protected document.
 */
export function showWordArtHandles(view: EditorView, overlay: HTMLElement): void {
	const box = selectedTextBox(view.state);
	const wordArt = box?.settings.wordArt;
	if (!box || !wordArt?.warp || !view.editable) return;
	const { selection } = view.state;
	const node = selection instanceof NodeSelection ? selection.node : undefined;
	if (!node) return;
	const control = createWordArtHandles(document, {
		locale: localeOf(view.dom),
		onCommit: (warp) => {
			if (view.isDestroyed || !view.editable || view.state.doc.nodeAt(box.pos) !== node) return;
			updateTextBox(view, box.pos, { ...box.settings, wordArt: { ...wordArt, warp } }, true);
		},
	});
	control.element.style.inset = insets(node.attrs.textBoxContent);
	control.update(wordArt.warp);
	overlay.replaceChildren(control.element);
	control.resumeFocus();
}
