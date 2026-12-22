import type { DrawingTextWarp } from 'ooxml-core/drawingml';
import {
	warpAdjustmentValues,
	warpHandlePoint,
	warpPresetAdjustments,
	warpValueAt,
	withWarpAdjustment,
	type WarpAdjustment,
} from 'ooxml-core/drawingml/word-art-handles';
import { trackPointerGesture } from '../pointer-gesture';
import { wordArtEditText } from './word-art-edit-strings';

export interface WordArtHandlesOptions {
	locale: string;
	/** The transform while a handle is dragged, and the original again when the drag is cancelled. */
	onPreview?(warp: DrawingTextWarp): void;
	/** The transform a drag or key press ends with; called once per gesture. */
	onCommit(warp: DrawingTextWarp): void;
}

const CSS = `.office-warp-handles{position:absolute;inset:0;z-index:5;pointer-events:none}
.office-warp-handle{position:absolute;width:11px;height:11px;margin:-6px 0 0 -6px;padding:0;border:1px solid #6b5900;background:#ffd400;transform:rotate(45deg);pointer-events:auto;cursor:move;touch-action:none}
.office-warp-handle:focus-visible{outline:2px solid var(--office-accent,#0f6cbd);outline-offset:2px}
@media (forced-colors:active){.office-warp-handle{background:Highlight;border-color:CanvasText}}`;

/** The handle an edit was made with, until the surface has drawn the object again. */
let resume: number | undefined;

function rememberHandle(doc: Document, index: number): void {
	resume = index;
	const events = new AbortController();
	const forget = () => {
		resume = undefined;
		events.abort();
	};
	for (const name of ['pointerdown', 'keydown'] as const)
		doc.addEventListener(name, forget, { capture: true, signal: events.signal });
}

/**
 * The yellow handles of a WordArt transform, laid over the text's box: a drag changes the
 * adjustment, and the arrow keys move it by a hundredth of its range (a tenth with Shift).
 */
export function createWordArtHandles(doc: Document, options: WordArtHandlesOptions) {
	const element = doc.createElement('div');
	element.className = 'office-warp-handles';
	const style = doc.createElement('style');
	style.textContent = CSS;
	let warp: DrawingTextWarp | undefined;
	let buttons: HTMLButtonElement[] = [];
	let cancel: (() => void) | undefined;

	const place = (shown: DrawingTextWarp) => {
		const values = warpAdjustmentValues(shown);
		buttons.forEach((button, index) => {
			const point = warpHandlePoint(shown, index, 100, 100);
			if (!point) return;
			button.style.left = `${point.x}%`;
			button.style.top = `${point.y}%`;
			button.setAttribute('aria-valuenow', String(values[index]));
		});
	};
	const press = (
		event: PointerEvent,
		item: WarpAdjustment,
		index: number,
		button: HTMLButtonElement,
	) => {
		// The surface under the handle must not start a move of the object.
		event.stopPropagation();
		if (event.button !== 0 || !warp) return;
		event.preventDefault();
		button.focus();
		cancel?.();
		const start = warp;
		let next = start;
		try {
			button.setPointerCapture?.(event.pointerId);
		} catch {
			/* Synthetic pointers cannot be captured. */
		}
		cancel = trackPointerGesture(button, event.pointerId, {
			move: (move) => {
				const box = element.getBoundingClientRect();
				const point = { x: move.clientX - box.left, y: move.clientY - box.top };
				next = withWarpAdjustment(start, item, warpValueAt(item, point, box.width, box.height));
				place(next);
				options.onPreview?.(next);
			},
			commit: () => {
				cancel = undefined;
				if (JSON.stringify(next) === JSON.stringify(start)) return;
				warp = next;
				rememberHandle(doc, index);
				options.onCommit(next);
			},
			cancel: () => {
				cancel = undefined;
				place(start);
				options.onPreview?.(start);
			},
		});
	};
	const key = (event: KeyboardEvent, item: WarpAdjustment, index: number) => {
		if (event.key === 'Escape' && cancel) {
			event.preventDefault();
			event.stopPropagation();
			cancel();
			return;
		}
		const direction = { ArrowLeft: -1, ArrowUp: -1, ArrowRight: 1, ArrowDown: 1 }[event.key];
		if (!direction || !warp || cancel || event.ctrlKey || event.altKey || event.metaKey) return;
		event.preventDefault();
		// The arrow keys of the surface would move the whole object.
		event.stopPropagation();
		const step = ((item.max - item.min) / 100) * (event.shiftKey ? 10 : 1);
		const value = warpAdjustmentValues(warp)[index] ?? item.default;
		const next = withWarpAdjustment(warp, item, value + direction * step);
		if (JSON.stringify(next) === JSON.stringify(warp)) return;
		warp = next;
		place(next);
		rememberHandle(doc, index);
		options.onCommit(next);
	};

	return {
		element,
		/** Shows the handles of `next`; none for a preset without adjustments. */
		update(next: DrawingTextWarp | undefined): void {
			cancel?.();
			const same = warp && next && warp.preset === next.preset;
			warp = next;
			if (!same) {
				const items = next ? warpPresetAdjustments(next.preset) : [];
				buttons = items.map((item, index) => {
					const button = doc.createElement('button');
					button.type = 'button';
					button.className = 'office-warp-handle';
					button.setAttribute('role', 'slider');
					button.setAttribute(
						'aria-label',
						wordArtEditText(options.locale, 'adjust', { n: index + 1 }),
					);
					button.setAttribute('aria-valuemin', String(item.min));
					button.setAttribute('aria-valuemax', String(item.max));
					button.addEventListener('pointerdown', (event) => press(event, item, index, button));
					button.addEventListener('keydown', (event) => key(event, item, index));
					return button;
				});
				element.replaceChildren(style, ...buttons);
			}
			if (next) place(next);
		},
		/**
		 * After the element is in the page: puts the focus back on the handle an edit just used, when
		 * that edit made the surface draw its handles anew.
		 */
		resumeFocus(): void {
			if (resume === undefined) return;
			buttons[resume]?.focus({ preventScroll: true });
			resume = undefined;
		},
		cancel: () => cancel?.(),
	};
}
