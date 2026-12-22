/**
 * Redraws of the stage that nobody asked for (the rest of a long deck, a font's outlines, the
 * chart engine arriving) and that would take something away from under the pointer.
 *
 * A redraw replaces every node of the slide. Between the two presses of a double-click the
 * browser then sees two single clicks, and an editor that lives inside a shape, such as a
 * SmartArt node's, goes with the shape. Such a redraw waits until the user is done.
 */

/** A second press this soon after the first may still make a double-click. */
const DOUBLE_CLICK_MS = 500;
const POLL_MS = 100;

/** In use: a press held down, a field being typed in, or a SmartArt node's colours on offer. */
const IN_USE =
	':active, textarea:focus, input:focus, [contenteditable]:focus, .pptxv-smartart-node-swatches';

export interface StageRedrawHold {
	/** Whether a redraw now would interrupt the user. */
	busy(): boolean;
	/** Redraw as soon as it interrupts nothing: at once when the stage is not in use. */
	request(): void;
	destroy(): void;
}

export function createStageRedrawHold(deps: {
	/** Holds the stage for the life of the viewer; the stage itself is replaced. */
	container: HTMLElement;
	getStageWrap(): HTMLElement;
	redraw(): void;
}): StageRedrawHold {
	let lastPress = Number.NEGATIVE_INFINITY;
	let timer: ReturnType<typeof setTimeout> | undefined;
	const onPress = (event: Event): void => {
		if (event.target instanceof Node && deps.getStageWrap().contains(event.target)) {
			lastPress = performance.now();
		}
	};
	deps.container.addEventListener('pointerdown', onPress, true);

	const busy = (): boolean =>
		performance.now() - lastPress < DOUBLE_CLICK_MS ||
		deps.getStageWrap().querySelector(IN_USE) !== null;
	const request = (): void => {
		clearTimeout(timer);
		if (busy()) {
			timer = setTimeout(request, POLL_MS);
		} else {
			deps.redraw();
		}
	};
	return {
		busy,
		request,
		destroy() {
			clearTimeout(timer);
			deps.container.removeEventListener('pointerdown', onPress, true);
		},
	};
}
