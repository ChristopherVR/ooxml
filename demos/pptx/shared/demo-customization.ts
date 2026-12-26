/**
 * Demo-only plumbing for the UI customisation model, shared by all five demos
 * so the framework-neutral e2e spec (`e2e/ui-customization.spec.ts`) can drive
 * every binding the same way: `?customization=<url-encoded JSON>` seeds the
 * viewer's `customization` prop / input / option with a `ViewerCustomization`
 * object. The imperative helpers are reached through the live component
 * handle every demo already exposes as `window.__pptxViewer` in development
 * (see `demos/dev-viewer-handle.ts`).
 *
 * Kept framework- and binding-agnostic on purpose (no import of any viewer
 * package): the value is structurally a `ViewerCustomization`, and each demo
 * narrows it to its binding's exported type at the call site.
 */

import { sampleProofing, wantsSampleProofing } from '../../sample-proofing';

/** Read `?customization=` from `search` (the page query string). */
export function parseDemoCustomization(search: string): Record<string, unknown> | undefined {
	const raw = new URLSearchParams(search).get('customization');
	if (!raw) {
		return undefined;
	}
	try {
		const parsed: unknown = JSON.parse(raw);
		return parsed && typeof parsed === 'object' && !Array.isArray(parsed)
			? (parsed as Record<string, unknown>)
			: undefined;
	} catch {
		console.warn('Ignoring ?customization=: not valid JSON');
		return undefined;
	}
}

/**
 * The customisation for the current page, or `undefined` when none was given. Only a development
 * server and the build for the browser tests take one: on the public demos a link that somebody
 * sends must not change privacy and trust settings, such as online speech recognition or linked
 * web content. Everywhere, `?proofing=1` adds the sample services that mark spelling and grammar
 * while a text box is edited: they are part of the page and send nothing.
 */
export function currentDemoCustomization(
	development: boolean,
): Record<string, unknown> | undefined {
	if (typeof window === 'undefined') {
		return undefined;
	}
	const customization = development ? parseDemoCustomization(window.location.search) : undefined;
	return wantsSampleProofing() ? { ...customization, proofing: sampleProofing() } : customization;
}
