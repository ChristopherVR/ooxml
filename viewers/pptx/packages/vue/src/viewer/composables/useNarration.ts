import { createNarrationController } from 'ooxml-ui/pptx';
import type { NarrationHost, NarrationStart } from 'ooxml-ui/pptx';
import { inject, onScopeDispose, provide } from 'vue';
import type { InjectionKey } from 'vue';

type RecordNarration = (from: NarrationStart) => void;

export const NarrationKey: InjectionKey<{
	record: RecordNarration;
	canEdit: () => boolean;
}> = Symbol('pptx-narration');

/**
 * Record > From Beginning and From Current Slide: gives the shared controller this viewer, and the
 * ribbon the command.
 */
export function provideNarration(host: NarrationHost): void {
	const controller = createNarrationController(host);
	onScopeDispose(controller.dispose);
	provide(NarrationKey, { record: controller.start, canEdit: () => host.canEdit() });
}

/** What the Record commands do; `otherwise` where no viewer is around the ribbon, or it only reads. */
export function useRecordNarration(otherwise: () => (() => void) | undefined): RecordNarration {
	const narration = inject(NarrationKey, undefined);
	return (from) => (narration?.canEdit() ? narration.record(from) : otherwise()?.());
}
