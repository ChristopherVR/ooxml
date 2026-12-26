import { createCoachController } from 'ooxml-ui/pptx';
import type { CoachHost } from 'ooxml-ui/pptx';
import { inject, onScopeDispose, provide } from 'vue';
import type { InjectionKey } from 'vue';

export const CoachKey: InjectionKey<() => void> = Symbol('pptx-coach');

/**
 * Slide Show > Rehearse with Coach: gives the shared controller this viewer, and the Slide Show
 * tab the command.
 */
export function provideCoach(host: CoachHost): void {
	const controller = createCoachController(host);
	onScopeDispose(controller.dispose);
	provide(CoachKey, controller.start);
}

/** What the command does; undefined in a ribbon without a viewer. */
export const useRehearseWithCoach = (): (() => void) | undefined => inject(CoachKey, undefined);
