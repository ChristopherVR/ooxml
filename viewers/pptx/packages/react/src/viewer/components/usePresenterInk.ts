import { createPresenterInkPointerHandlers } from 'ooxml-ui/pptx';
import type { PresentationSnapshot, PresenterInkPointerHandlers } from 'ooxml-ui/pptx';
import { useMemo, useRef } from 'react';

/**
 * The presenter console's ink capture on its current-slide box, on the shared
 * `createPresenterInkPointerHandlers` (`createPresenterInkInput` bound to the
 * box's pointer events: pen, highlighter, eraser and laser into the session
 * snapshot, which the audience display mirrors). Points are measured against
 * the box the handlers are spread on, the slide itself; a cancelled touch ends
 * the stroke as a pointer up does.
 */
export function usePresenterInk(
	snapshot: PresentationSnapshot,
	onUpdate: (patch: Partial<PresentationSnapshot>) => void,
): PresenterInkPointerHandlers {
	// The input reads the latest snapshot and callback through a ref, so one
	// instance (and its stroke in progress) lives as long as the console.
	const latest = useRef({ snapshot, onUpdate });
	latest.current = { snapshot, onUpdate };
	return useMemo(
		() =>
			createPresenterInkPointerHandlers({
				getSnapshot: () => latest.current.snapshot,
				update: (patch) => latest.current.onUpdate(patch),
			}),
		[],
	);
}
