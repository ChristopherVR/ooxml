import { accessibilityPreferences } from './accessibility-preferences';

/** How a scroll moves: at once when the person or their device asks for less motion. */
export const scrollMotion = (): ScrollBehavior =>
	accessibilityPreferences().reduceMotion ||
	globalThis.matchMedia?.('(prefers-reduced-motion: reduce)').matches
		? 'auto'
		: 'smooth';
