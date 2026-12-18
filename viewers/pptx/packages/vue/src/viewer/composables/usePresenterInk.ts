/**
 * The presenter console's ink capture on its current-slide box, on the shared
 * `createPresenterInkPointerHandlers` (`createPresenterInkInput` bound to the
 * box's pointer events): the armed pen, highlighter, eraser or laser draws into
 * the session snapshot, which the audience display mirrors. Points are measured
 * against the element the handlers are bound to, which must be the slide box
 * itself, so a letterboxed pane never skews a point.
 *
 * Used by the desktop console's `PresenterStagePane` and the phone console
 * `MobilePresenterView`.
 */
import { createPresenterInkPointerHandlers } from 'ooxml-ui/pptx';
import type { PresentationSnapshot, PresenterInkPointerHandlers } from 'ooxml-ui/pptx';

export function usePresenterInk(
	getSnapshot: () => PresentationSnapshot,
	update: (patch: Partial<PresentationSnapshot>) => void,
): PresenterInkPointerHandlers {
	return createPresenterInkPointerHandlers({ getSnapshot, update });
}
