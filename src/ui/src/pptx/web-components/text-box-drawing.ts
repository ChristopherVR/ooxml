import { DRAW_STAGE } from '../render/draw-canvas';
import { clientToSlidePoint } from '../render/edit-points/edit-points-dom';
import { drawnTextBoxBounds } from '../render/editor-insert';
import { insertLabel, type RibbonInsertState } from '../render/ribbon-insert-state';

/** A single pointer gesture. The host owns the actual undoable insertion. */
export function createTextBoxDrawing(host: HTMLElement, read: () => RibbonInsertState) {
	const doc = host.ownerDocument;
	let session: { cancel(): void; current(): boolean } | undefined;
	function cancel() {
		session?.cancel();
		session = undefined;
	}

	function start() {
		cancel();
		const state = read();
		const target = state.getGraphicTarget?.();
		const slide = target?.slides[target.slideIndex];
		const stage = host.closest('[data-pptx-editor-chrome]')?.querySelector<HTMLElement>(DRAW_STAGE);
		if (!state.editable || !target?.insertTextBox || !slide || !stage) return;
		const { width, height } = target.canvasSize;
		if (!(width > 0 && height > 0)) return;

		const layer = doc.createElement('div');
		layer.dataset.pptxDrawTextBox = '';
		layer.style.cssText =
			'position:absolute;inset:0;z-index:10000;cursor:crosshair;touch-action:none;user-select:none;pointer-events:auto';
		const hint = doc.createElement('span');
		hint.setAttribute('role', 'status');
		hint.style.cssText =
			'position:absolute;top:12px;left:50%;transform:translateX(-50%);padding:6px 12px;border-radius:4px;background:var(--pptx-popover,#fff);color:var(--pptx-popover-foreground,#222);box-shadow:0 1px 6px #0003;font:14px/1.4 system-ui;text-align:center;pointer-events:none';
		const preview = doc.createElement('div');
		preview.style.cssText =
			'position:absolute;box-sizing:border-box;border:2px dashed var(--pptx-primary,#b7472a);background:color-mix(in srgb,var(--pptx-primary,#b7472a) 8%,transparent);pointer-events:none';
		preview.hidden = true;
		layer.append(hint, preview);
		stage.append(layer);
		hint.textContent = insertLabel(state, [
			'pptx.insert.drawTextBoxHint',
			'Drag on the slide to draw a text box. Press Esc to cancel.',
		]);

		const listeners = new AbortController();
		const { signal } = listeners;
		const live = () => {
			const next = read();
			const current = next.editable ? next.getGraphicTarget?.() : undefined;
			return layer.isConnected &&
				current?.slides[current.slideIndex] === slide &&
				current.canvasSize.width === width &&
				current.canvasSize.height === height
				? current.insertTextBox
				: undefined;
		};
		session = {
			current: () => !!live(),
			cancel() {
				listeners.abort();
				layer.remove();
			},
		};

		const point = (event: PointerEvent) =>
			clientToSlidePoint(layer, event.clientX, event.clientY, width, height);
		let drag:
			| { id: number; start: ReturnType<typeof point>; clientX: number; clientY: number }
			| undefined;
		function bounds(event: PointerEvent) {
			if (!drag || drag.id !== event.pointerId) return;
			event.stopPropagation();
			const tap = Math.hypot(event.clientX - drag.clientX, event.clientY - drag.clientY) < 3;
			return drawnTextBoxBounds({ width, height }, drag.start, point(event), tap);
		}

		layer.addEventListener(
			'pointerdown',
			(event) => {
				event.stopPropagation();
				event.preventDefault();
				if (event.button !== 0 || drag) return;
				drag = {
					id: event.pointerId,
					start: point(event),
					clientX: event.clientX,
					clientY: event.clientY,
				};
				layer.setPointerCapture?.(event.pointerId);
				hint.hidden = true;
			},
			{ signal },
		);
		layer.addEventListener(
			'pointermove',
			(event) => {
				const box = bounds(event);
				if (!box) return;
				preview.hidden = false;
				preview.style.left = (box.x / width) * 100 + '%';
				preview.style.top = (box.y / height) * 100 + '%';
				preview.style.width = (box.width / width) * 100 + '%';
				preview.style.height = (box.height / height) * 100 + '%';
			},
			{ signal },
		);
		layer.addEventListener(
			'pointerup',
			(event) => {
				const box = bounds(event);
				if (!box) return;
				const insert = live();
				cancel();
				insert?.(box);
			},
			{ signal },
		);
		for (const type of ['pointercancel', 'lostpointercapture'] as const) {
			layer.addEventListener(
				type,
				(event) => {
					if (drag?.id === event.pointerId) cancel();
				},
				{ signal },
			);
		}
		doc.addEventListener(
			'pointerdown',
			(event) => {
				if (!event.composedPath().includes(layer)) cancel();
			},
			{ capture: true, signal },
		);
		doc.addEventListener(
			'keydown',
			(event) => {
				if (event.key === 'Escape') {
					event.preventDefault();
					event.stopImmediatePropagation();
					cancel();
					host
						.querySelector<HTMLButtonElement>(
							'[data-ribbon-control="insert.text.textBox"] .trigger',
						)
						?.focus();
				} else if (event.key === 'Tab') cancel();
			},
			{ capture: true, signal },
		);
		doc.defaultView?.addEventListener('blur', cancel, { signal });
	}

	return {
		start,
		cancel,
		sync() {
			if (session && !session.current()) cancel();
		},
	};
}
