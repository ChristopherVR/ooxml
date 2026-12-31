import {
	accessibilityPreferences,
	onAccessibilityPreferences,
	type AccessibilityPreferences,
} from './accessibility-preferences';
import { AccessibilityWatch, type AccessibilityCheck } from './accessibility-watch';
import { playFeedbackTone, type FeedbackCue } from './feedback-sound';
import { followScreenTips } from './screen-tips';

export interface AccessibilityHost {
	/** The editor element: `accessibility-modes.css` in its shadow root reads what is set here. */
	element: HTMLElement;
	/** The parts whose ScreenTips follow the settings; never the document's own content. */
	chrome: readonly HTMLElement[];
	/** The event the editor dispatches on itself when something goes wrong. */
	problemEvent?: string;
	check?: AccessibilityCheck;
	/** Redraws what the settings change in the product itself. */
	changed?(preferences: Readonly<AccessibilityPreferences>): void;
}

export interface AccessibilityFollower {
	/** Call with every render, so that an edit is checked once the work pauses. */
	touch(): void;
	detach(): void;
}

/** "Provide feedback with sound", when it is on. */
export function giveFeedback(cue: FeedbackCue): void {
	const { soundFeedback, soundScheme } = accessibilityPreferences();
	if (soundFeedback) playFeedbackTone(soundScheme, cue);
}

/** Puts File > Options > Accessibility to work in one editor, now and after each change. */
export function followAccessibility(host: AccessibilityHost): AccessibilityFollower {
	const { element, problemEvent } = host;
	const watch = host.check && new AccessibilityWatch(host.check);
	const apply = (preferences: Readonly<AccessibilityPreferences>) => {
		element.toggleAttribute('data-office-reduce-motion', preferences.reduceMotion);
		element.toggleAttribute('data-office-strong-focus', preferences.strongFocus);
		if (watch) watch.enabled = preferences.checkWhileWorking;
		host.changed?.(preferences);
	};
	const problem = () => giveFeedback('problem');
	const stops = [onAccessibilityPreferences(apply), ...host.chrome.map(followScreenTips)];
	if (problemEvent) element.addEventListener(problemEvent, problem);
	apply(accessibilityPreferences());
	return {
		touch: () => watch?.touch(),
		detach() {
			for (const stop of stops) stop();
			watch?.stop();
			if (problemEvent) element.removeEventListener(problemEvent, problem);
		},
	};
}
