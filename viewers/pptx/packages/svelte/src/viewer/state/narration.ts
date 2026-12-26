import { createNarrationController } from 'ooxml-ui/pptx';
import type { NarrationHost, NarrationStart } from 'ooxml-ui/pptx';
import { getContext, onDestroy, setContext } from 'svelte';

type RecordNarration = (from: NarrationStart) => void;

export const NARRATION_KEY = Symbol('pptx-narration');

interface Narration {
	record: RecordNarration;
	canEdit: () => boolean;
}

/**
 * Record > From Beginning and From Current Slide: gives the shared controller this viewer, and the
 * ribbon the command. Call it while the viewer is set up.
 */
export function provideNarration(host: NarrationHost): void {
	const controller = createNarrationController(host);
	onDestroy(controller.dispose);
	setContext<Narration>(NARRATION_KEY, {
		record: controller.start,
		canEdit: () => host.canEdit(),
	});
}

/** What the Record commands do; `otherwise` where no viewer is around the ribbon, or it only reads. */
export function useRecordNarration(): (from: NarrationStart, otherwise?: () => void) => void {
	const narration = getContext<Narration | undefined>(NARRATION_KEY);
	return (from, otherwise) => (narration?.canEdit() ? narration.record(from) : otherwise?.());
}
