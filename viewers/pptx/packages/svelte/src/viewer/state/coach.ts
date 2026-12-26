import { createCoachController } from 'ooxml-ui/pptx';
import type { CoachHost } from 'ooxml-ui/pptx';
import { getContext, onDestroy, setContext } from 'svelte';

export const COACH_KEY = Symbol('pptx-coach');

/**
 * Slide Show > Rehearse with Coach: gives the shared controller this viewer, and the Slide Show
 * tab the command. Call it while the viewer is set up.
 */
export function provideCoach(host: CoachHost): void {
	const controller = createCoachController(host);
	onDestroy(controller.dispose);
	setContext(COACH_KEY, controller.start);
}

/** What the command does; undefined in a ribbon without a viewer. */
export const useRehearseWithCoach = (): (() => void) | undefined =>
	getContext<(() => void) | undefined>(COACH_KEY);
