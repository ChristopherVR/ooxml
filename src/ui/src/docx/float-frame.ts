// What a selected floating object of a page is moved and sized with: its frame with eight handles,
// the drag of a handle or of the object itself, and the arrow keys. Shared by the floats of the text
// (`print-float-selection.ts`) and those of an open header or footer (`print-story-floats.ts`).
import { CURSORS, place } from './print-float-locate';
import {
	FLOAT_HANDLES,
	NUDGE_PX,
	moveBox,
	resizeBox,
	type FloatBox,
	type FloatHandle,
} from './print-float-geometry';

/** The frame of an object at `box`, turned as the object is. */
export function floatFrame(box: FloatBox, rotation: number): HTMLElement {
	const frame = document.createElement('div');
	frame.className = 'dve-print-float-frame';
	frame.setAttribute('aria-hidden', 'true');
	const cursorOffset = Math.round(rotation / 45);
	for (const [index, handle] of FLOAT_HANDLES.entries()) {
		const grip = document.createElement('span');
		grip.className = 'dve-print-float-handle';
		grip.dataset.floatHandle = handle;
		grip.style.cursor = CURSORS[FLOAT_HANDLES[(index + cursorOffset + 8) % 8] ?? handle];
		frame.append(grip);
	}
	place(frame, box);
	if (rotation) frame.style.rotate = `${rotation}deg`;
	return frame;
}

export interface FloatDrag {
	/** Screen pixels to a pixel of the page. */
	scale: number;
	start: FloatBox;
	/** The handle dragged; the object itself moves without one. */
	handle: FloatHandle | undefined;
	rotation: number;
	lockAspect: boolean;
	show(box: FloatBox): void;
	/** `box` is undefined when the press never became a drag. */
	done(box: FloatBox | undefined): void;
}

/** Follows the pointer from `event` until it is released. */
export function trackFloatDrag(event: PointerEvent, drag: FloatDrag): void {
	let box: FloatBox | undefined;
	const move = (moveEvent: PointerEvent) => {
		const dx = (moveEvent.clientX - event.clientX) / drag.scale;
		const dy = (moveEvent.clientY - event.clientY) / drag.scale;
		if (!box && Math.hypot(dx, dy) < 3) return;
		box = drag.handle
			? resizeBox(drag.start, drag.handle, dx, dy, drag.lockAspect, drag.rotation)
			: moveBox(drag.start, dx, dy);
		drag.show(box);
	};
	const finish = () => {
		window.removeEventListener('pointermove', move);
		window.removeEventListener('pointerup', finish);
		window.removeEventListener('pointercancel', finish);
		drag.done(box);
	};
	window.addEventListener('pointermove', move);
	window.addEventListener('pointerup', finish);
	window.addEventListener('pointercancel', finish);
}

/** How far an arrow key moves the selected object, 1 pixel with Ctrl; undefined for other keys. */
export function nudgeOf(event: KeyboardEvent): readonly [number, number] | undefined {
	if (event.altKey || event.metaKey || event.shiftKey) return undefined;
	const step = event.ctrlKey ? 1 : NUDGE_PX;
	const moves: Record<string, readonly [number, number]> = {
		ArrowLeft: [-step, 0],
		ArrowRight: [step, 0],
		ArrowUp: [0, -step],
		ArrowDown: [0, step],
	};
	return moves[event.key];
}
