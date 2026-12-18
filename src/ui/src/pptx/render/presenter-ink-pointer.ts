/**
 * The presenter console's ink capture bound to pointer events, decided once
 * for every binding.
 *
 * {@link createPresenterInkInput} works in slide fractions; each console used
 * to wrap it in the same few lines of its own (React's and Vue's
 * `usePresenterInk`, Angular's `presenterConsoleInk`, Svelte's stage): measure
 * the event against the element the handlers are bound to, capture the pointer
 * when a stroke starts, and end the stroke on pointer up or cancel. The phone
 * consoles need the same again, so the wrapper lives here.
 *
 * The handlers must be bound to the slide box itself: points are fractions of
 * the element the event's `currentTarget` names, so a letterboxed pane around
 * the slide would skew every point.
 *
 * @module render/presenter-ink-pointer
 */
import { createPresenterInkInput, presenterInkPoint } from './presenter-ink-mirror';
import type { PresenterInkInputDeps } from './presenter-ink-mirror';

/**
 * What the handlers read from a pointer event: a DOM `PointerEvent` and a
 * framework's synthetic pointer event both fit.
 */
export interface PresenterInkPointerEvent {
	readonly clientX: number;
	readonly clientY: number;
	/** The `buttons` mask (1 = primary held). */
	readonly buttons: number;
	readonly pointerId: number;
	/** The slide box the handler is bound to. */
	readonly currentTarget: EventTarget | null;
}

/** Pointer handlers for the slide box; cancel ends a stroke as up does. */
export interface PresenterInkPointerHandlers {
	onPointerDown(event: PresenterInkPointerEvent): void;
	onPointerMove(event: PresenterInkPointerEvent): void;
	onPointerUp(): void;
	onPointerCancel(): void;
}

interface SlideBox {
	getBoundingClientRect(): { left: number; top: number; width: number; height: number };
	setPointerCapture?(pointerId: number): void;
}

function slideBox(event: PresenterInkPointerEvent): SlideBox | null {
	const target = event.currentTarget as Partial<SlideBox> | null;
	return typeof target?.getBoundingClientRect === 'function' ? (target as SlideBox) : null;
}

/**
 * Pointer handlers that draw with the armed tool into the presenter session
 * snapshot (shared {@link createPresenterInkInput}), measured against the
 * element they are bound to.
 */
export function createPresenterInkPointerHandlers(
	deps: PresenterInkInputDeps,
): PresenterInkPointerHandlers {
	const input = createPresenterInkInput(deps);
	const up = (): void => input.pointerUp();
	return {
		onPointerDown(event) {
			const box = slideBox(event);
			if (box && input.pointerDown(presenterInkPoint(event, box.getBoundingClientRect()))) {
				box.setPointerCapture?.(event.pointerId);
			}
		},
		onPointerMove(event) {
			const box = slideBox(event);
			if (box) {
				input.pointerMove(presenterInkPoint(event, box.getBoundingClientRect()), event.buttons);
			}
		},
		onPointerUp: up,
		// A cancelled touch (the browser took the gesture) ends the stroke too.
		onPointerCancel: up,
	};
}
