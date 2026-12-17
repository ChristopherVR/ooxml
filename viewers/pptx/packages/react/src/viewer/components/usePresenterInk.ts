import { createPresenterInkInput, presenterInkPoint } from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import { useCallback, useMemo, useRef } from 'react';

/**
 * The presenter console's ink capture on its current-slide box, on the shared
 * `createPresenterInkInput` (pen, highlighter, eraser and laser into the session
 * snapshot, which the audience display mirrors). Points are measured against
 * the box the handlers are spread on, the slide itself.
 */
export function usePresenterInk(
	snapshot: PresentationSnapshot,
	onUpdate: (patch: Partial<PresentationSnapshot>) => void,
) {
	// The input reads the latest snapshot and callback through a ref, so one
	// instance (and its stroke in progress) lives as long as the console.
	const latest = useRef({ snapshot, onUpdate });
	latest.current = { snapshot, onUpdate };
	const input = useMemo(
		() =>
			createPresenterInkInput({
				getSnapshot: () => latest.current.snapshot,
				update: (patch) => latest.current.onUpdate(patch),
			}),
		[],
	);
	const onPointerDown = useCallback(
		(event: React.PointerEvent<HTMLElement>) => {
			const point = presenterInkPoint(event, event.currentTarget.getBoundingClientRect());
			if (input.pointerDown(point)) {
				event.currentTarget.setPointerCapture(event.pointerId);
			}
		},
		[input],
	);
	const onPointerMove = useCallback(
		(event: React.PointerEvent<HTMLElement>) => {
			input.pointerMove(
				presenterInkPoint(event, event.currentTarget.getBoundingClientRect()),
				event.buttons,
			);
		},
		[input],
	);
	const onPointerUp = useCallback(() => input.pointerUp(), [input]);
	// A cancelled touch (the browser took the gesture) ends the stroke too.
	return { onPointerDown, onPointerMove, onPointerUp, onPointerCancel: onPointerUp };
}
