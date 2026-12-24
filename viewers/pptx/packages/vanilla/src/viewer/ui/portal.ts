/**
 * Overlays the viewer mounts on `document.body`, outside its own root.
 *
 * Nothing around them says which language the viewer shows, and the interface fonts of Japanese,
 * Korean and Chinese depend on it, so every such overlay is marked with the viewer's language.
 *
 * @module viewer/ui/portal
 */
import { displayLanguageFor, setDisplayLanguage } from 'ooxml-ui/pptx';

import type { Translator } from '../i18n';

/** Mark overlays with the language `t` translates to (else the focused viewer's). */
export function markPortalLanguage(
	doc: Document,
	t: Translator,
	...portals: readonly HTMLElement[]
): void {
	setDisplayLanguage(t.language ?? displayLanguageFor(null, doc), ...portals);
}

/** Append overlays to the page, marked with the viewer's language. */
export function mountPortal(
	doc: Document,
	t: Translator,
	...portals: readonly HTMLElement[]
): void {
	markPortalLanguage(doc, t, ...portals);
	doc.body.append(...portals);
}
