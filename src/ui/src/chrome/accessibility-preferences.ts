import type { OfficeOptionValues } from '../dialog/options-controls';

/**
 * File > Options > Accessibility of Word, Excel and Visio: one set of choices for the whole suite,
 * kept on this device, so what helps a person in one editor helps in the next one they open.
 * PowerPoint keeps its own options store (`pptx/render/options`).
 */

/** Office's ScreenTip style: with the description, the name alone, or none. */
export type ScreenTipStyle = 'descriptions' | 'plain' | 'off';
export type SoundScheme = 'modern' | 'classic';

export interface AccessibilityPreferences {
	/** Check while the user works and show the result in the status bar. */
	checkWhileWorking: boolean;
	soundFeedback: boolean;
	soundScheme: SoundScheme;
	screenTipStyle: ScreenTipStyle;
	screenTipShortcuts: boolean;
	/** No animation, transition or smooth scrolling, as the device setting asks for. */
	reduceMotion: boolean;
	/** A wider focus ring around the control that has the keyboard focus. */
	strongFocus: boolean;
	/** Excel: the arguments of the function being typed. */
	functionTips: boolean;
	/** Excel: a band along the row and column of the active cell. */
	focusCell: boolean;
	/** Excel: what a screen reader hears with a cell besides its place and value. */
	readHeaders: boolean;
	readFormulas: boolean;
	readComments: boolean;
}

export const ACCESSIBILITY_DEFAULTS: Readonly<AccessibilityPreferences> = {
	checkWhileWorking: false,
	soundFeedback: false,
	soundScheme: 'modern',
	screenTipStyle: 'descriptions',
	screenTipShortcuts: true,
	reduceMotion: false,
	strongFocus: false,
	functionTips: true,
	focusCell: false,
	readHeaders: true,
	readFormulas: true,
	readComments: true,
};

export const ACCESSIBILITY_STORAGE_KEY = 'ooxml.accessibility';

const CHOICES: Readonly<Record<string, readonly unknown[]>> = {
	soundScheme: ['modern', 'classic'],
	screenTipStyle: ['descriptions', 'plain', 'off'],
};

/** `source` (a saved record or the dialog's values) laid over `base`; what does not fit is ignored. */
export function mergeAccessibility(
	base: Readonly<AccessibilityPreferences>,
	source: unknown,
): AccessibilityPreferences {
	const next: Record<string, unknown> = { ...base };
	if (source && typeof source === 'object')
		for (const key of Object.keys(ACCESSIBILITY_DEFAULTS)) {
			const value: unknown = Object.hasOwn(source, key) ? Reflect.get(source, key) : undefined;
			const fits = CHOICES[key]?.includes(value) ?? typeof value === 'boolean';
			if (fits) next[key] = value;
		}
	return next as unknown as AccessibilityPreferences;
}

type Listener = (preferences: Readonly<AccessibilityPreferences>) => void;
const listeners = new Set<Listener>();
/** What this page uses when storage is unavailable, and the last value read from it. */
let memory: AccessibilityPreferences | undefined;
/** The last edit could not be saved, so only `memory` has it. */
let isSessionOnly = false;

const storage = (): Storage | undefined => {
	try {
		return globalThis.localStorage;
	} catch {
		return undefined;
	}
};

export function accessibilityPreferences(): Readonly<AccessibilityPreferences> {
	if (memory) return memory;
	let saved: unknown;
	try {
		saved = JSON.parse(storage()?.getItem(ACCESSIBILITY_STORAGE_KEY) ?? 'null');
	} catch {
		// Unreadable: the defaults.
	}
	return (memory = mergeAccessibility(ACCESSIBILITY_DEFAULTS, saved));
}

function publish(next: AccessibilityPreferences): void {
	memory = next;
	for (const listener of [...listeners]) listener(next);
}

/** Applies the dialog's edits. Returns whether any was an accessibility setting. */
export function applyAccessibilityOptions(
	values: OfficeOptionValues,
	changed: readonly string[],
): boolean {
	const edits = changed.filter((key) => Object.hasOwn(ACCESSIBILITY_DEFAULTS, key));
	if (!edits.length) return false;
	const patch = Object.fromEntries(edits.map((key) => [key, values[key]]));
	const next = mergeAccessibility(accessibilityPreferences(), patch);
	try {
		const device = storage();
		device?.setItem(ACCESSIBILITY_STORAGE_KEY, JSON.stringify(next));
		isSessionOnly = !device;
	} catch {
		isSessionOnly = true;
	}
	publish(next);
	return true;
}

function followStorage(event: StorageEvent): void {
	if (event.key !== ACCESSIBILITY_STORAGE_KEY && event.key !== null) return;
	memory = undefined;
	publish({ ...accessibilityPreferences() });
}

/** Calls `listener` after a change, here or in another tab; returns the unsubscribe. */
export function onAccessibilityPreferences(listener: Listener): () => void {
	if (!listeners.size) {
		globalThis.addEventListener?.('storage', followStorage);
		// Nobody followed the other tabs until now.
		if (!isSessionOnly) memory = undefined;
	}
	listeners.add(listener);
	return () => {
		listeners.delete(listener);
		if (!listeners.size) globalThis.removeEventListener?.('storage', followStorage);
	};
}
