// The adjustment handles of a selected WordArt's transform on the sheet. Loaded with the first
// one selected; a drag or key press is one undoable edit.
import { objectsLocked } from './drawing-keys';
import type { GridView } from './grid-view';

type Handles = typeof import('../../form/word-art-handles');
let handles: Handles | undefined;

const EMU_PER_PX = 9525;

/** Shows the handles on `node`, the selected drawing `index`, or takes them away. */
export function syncWordArtHandles(
	view: GridView,
	node: HTMLElement,
	index: number,
	selected: boolean,
): void {
	const shown = node.querySelector('.office-warp-handles');
	const drawing = view.sheet()?.drawings[index];
	const shape = drawing?.kind === 'unsupported' ? drawing.shape : undefined;
	const { wordArt, text } = shape ?? {};
	const editable =
		selected && wordArt?.warp && text && !shape?.rotation && !objectsLocked(view.ctx);
	if (!editable) {
		shown?.remove();
		return;
	}
	if (shown) return;
	if (!handles) {
		void import('../../form/word-art-handles').then(
			(module) => {
				handles = module;
				if (node.isConnected && node.classList.contains('xg-obj-sel'))
					syncWordArtHandles(view, node, index, true);
			},
			() => undefined,
		);
		return;
	}
	const sheet = view.sheetIndex();
	const control = handles.createWordArtHandles(view.doc, {
		locale: view.ctx.locale(),
		onCommit: (warp) => {
			const session = view.ctx.session();
			// The sheet may have changed under a long drag: only the drawing it started on is edited.
			if (!session || objectsLocked(view.ctx) || view.sheet()?.drawings[index] !== drawing) return;
			session.editWordArt(sheet, index, { text: text.text, style: { ...wordArt, warp } });
		},
	});
	const inset = (emu: number | undefined, fallback: number) =>
		`${(((emu ?? fallback) / EMU_PER_PX) * view.zoom()) / 100}px`;
	const { left, top, right, bottom } = text.insetsEmu ?? {};
	control.element.style.inset = [
		inset(top, 45720),
		inset(right, 91440),
		inset(bottom, 45720),
		inset(left, 91440),
	].join(' ');
	control.update(wordArt.warp);
	node.append(control.element);
	control.resumeFocus();
}
