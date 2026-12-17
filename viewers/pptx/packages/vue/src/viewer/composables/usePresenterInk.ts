/**
 * The presenter console's ink capture on its current-slide box, on the shared
 * `createPresenterInkInput`: the armed pen, highlighter, eraser or laser draws
 * into the session snapshot, which the audience display mirrors. Points are
 * measured against the element the handlers are bound to, which must be the
 * slide box itself, so a letterboxed pane never skews a point.
 *
 * Used by the desktop console's `PresenterStagePane` and the phone console
 * `MobilePresenterView`.
 */
import { createPresenterInkInput, presenterInkPoint } from 'ooxml-ui/pptx';
import type { PresentationInkPoint, PresentationSnapshot } from 'ooxml-ui/pptx';

export interface PresenterInkHandlers {
	onPointerDown(event: PointerEvent): void;
	onPointerMove(event: PointerEvent): void;
	onPointerUp(): void;
}

function slidePoint(event: PointerEvent): PresentationInkPoint {
	return presenterInkPoint(event, (event.currentTarget as HTMLElement).getBoundingClientRect());
}

export function usePresenterInk(
	getSnapshot: () => PresentationSnapshot,
	update: (patch: Partial<PresentationSnapshot>) => void,
): PresenterInkHandlers {
	const ink = createPresenterInkInput({ getSnapshot, update });
	return {
		onPointerDown(event) {
			if (ink.pointerDown(slidePoint(event))) {
				(event.currentTarget as HTMLElement).setPointerCapture?.(event.pointerId);
			}
		},
		onPointerMove(event) {
			ink.pointerMove(slidePoint(event), event.buttons);
		},
		onPointerUp() {
			ink.pointerUp();
		},
	};
}
