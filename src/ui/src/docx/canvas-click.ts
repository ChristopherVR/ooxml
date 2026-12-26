import { galleryControlAt, selectedPictureControl } from './repeating-item-state';
import { TextSelection } from 'prosemirror-state';
import type { EditorCore } from './editor-core';
import { attachPictureDrop } from './picture-drop';
import { attachTableResize } from './table-resize-loader';

const clamp = (value: number, low: number, high: number) =>
	Math.min(Math.max(value, low), Math.max(low, high));

/**
 * A press on the bare canvas (the gutter beside the pages, or around the Draft paper) lands on no
 * text, so the browser would focus the canvas and leave typing nowhere. Word puts the caret at the
 * nearest text instead; do the same in both surfaces.
 */
export function attachCanvasClick(core: EditorCore): void {
	const canvas = core.shell.canvas;
	if (!canvas) return;
	attachTableResize(core);
	// A click (or Enter) on an empty picture control opens the file chooser, as in Word.
	const choosePicture = () => {
		const view = core.targetView();
		if (!view?.editable || !selectedPictureControl(view.state)?.showingPlaceholder) return false;
		return core.inserts.handle({ type: 'controlPicture' });
	};
	// A click in the prompt of an empty gallery control lists its building blocks.
	const chooseGallery = () => {
		const view = core.targetView();
		const span = view?.editable ? galleryControlAt(view.state) : undefined;
		if (!view || !span?.control.showingPlaceholder) return;
		const { from, to } = view.state.selection;
		// Not a click beside the control, which leaves the caret at its edge.
		if (from < to || (from > span.from && to < span.to))
			core.inserts.handle({ type: 'controlGallery' });
	};
	canvas.addEventListener('click', (event) => {
		const { target } = event;
		if (target instanceof Element && target.closest('.dve-picture, .dve-print-picture'))
			choosePicture();
		else if (target instanceof Element && target.closest('.ProseMirror, .dve-print-pages'))
			chooseGallery();
	});
	canvas.addEventListener(
		'keydown',
		(event) => {
			if (event.key !== 'Enter' || event.isComposing || event.ctrlKey || event.altKey) return;
			if (!choosePicture()) return;
			event.preventDefault();
			event.stopPropagation();
		},
		true,
	);
	const editable = () => {
		const view = core.view;
		return view &&
			!view.isDestroyed &&
			view.editable &&
			!core.readOnly &&
			core.targetView() === view
			? view
			: undefined;
	};
	canvas.addEventListener('pointerdown', (event) => {
		const view = editable();
		if (!view || event.button !== 0) return;
		if (event.target !== canvas && event.target !== core.shell.paper) return;
		const frame = canvas.getBoundingClientRect();
		// A press on the scrollbar also targets the canvas; leave it to the browser.
		if (
			event.clientX - frame.left >= canvas.clientWidth ||
			event.clientY - frame.top >= canvas.clientHeight
		)
			return;
		if (core.pages.viewMode === 'print') {
			if (core.shell.printEditing?.selectNearest(event.clientX, event.clientY))
				event.preventDefault();
			return;
		}
		const box = view.dom.getBoundingClientRect();
		const found = view.posAtCoords({
			left: clamp(event.clientX, box.left + 1, box.right - 1),
			top: clamp(event.clientY, box.top + 1, box.bottom - 1),
		});
		if (!found) return;
		event.preventDefault();
		view.dispatch(
			view.state.tr.setSelection(TextSelection.near(view.state.doc.resolve(found.pos))),
		);
		view.focus();
	});
	// The canvas is focusable only so a read-only document has somewhere to take focus. A touch tap
	// focuses the tapped element when the gesture ends, after pointerdown; when the press placed the
	// caret, hand that focus back to the editor. Read-only content keeps its deliberate blur.
	let armed = 0;
	canvas.addEventListener(
		'pointerdown',
		(event) => {
			const target = event.target instanceof Element ? event.target : null;
			armed =
				editable() && event.button === 0 && !target?.closest('[data-read-only="true"]')
					? Date.now() + 1000
					: 0;
		},
		{ capture: true },
	);
	canvas.addEventListener('focus', (event) => {
		if (event.target === canvas && Date.now() < armed) editable()?.focus();
	});
	// A picture file dropped on the page lands at the nearest text, the way a click does.
	attachPictureDrop(canvas, {
		editableView: editable,
		placeCaret: (x, y) =>
			core.pages.viewMode === 'print' && Boolean(core.shell.printEditing?.selectNearest(x, y)),
		insert: (file) => core.inserts.insertPictureFile(file),
	});
}
