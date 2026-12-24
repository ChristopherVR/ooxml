/**
 * The display language of a dialog that is mounted outside its editor.
 *
 * The interface fonts of Japanese, Korean and Chinese are picked by `lang`, `locale` or
 * `data-office-language` on an enclosing element (`CJK_UI_FONTS` in `theme.ts`). A dialog on
 * `document.body` has no editor around it, so it must carry the editor's language itself.
 */
export const OFFICE_LANGUAGE_ATTRIBUTE = 'data-office-language';

/** The language set on `node` or its nearest ancestor, through shadow roots. */
function enclosingLanguage(node: Node | null | undefined): string | undefined {
	for (let current = node ?? null; current;) {
		if (current instanceof Element) {
			const language =
				current.getAttribute(OFFICE_LANGUAGE_ATTRIBUTE) ?? current.getAttribute('locale');
			if (language) return language;
		}
		current = current.parentNode ?? (current instanceof ShadowRoot ? current.host : null);
	}
	return undefined;
}

function focusedElement(doc: Document): Element | null {
	let active = doc.activeElement;
	while (active?.shadowRoot?.activeElement) active = active.shadowRoot.activeElement;
	return active;
}

/**
 * The language of the editor that opens a dialog: the one around `host`, else the one around the
 * focused control, else the page's editors' when they all agree. Undefined leaves the page's `lang`.
 */
export function displayLanguageFor(
	host: Node | null | undefined,
	doc: Document | null | undefined,
): string | undefined {
	const near = enclosingLanguage(host) ?? enclosingLanguage(doc && focusedElement(doc));
	if (near || !doc) return near;
	const editors = [...doc.querySelectorAll(`[${OFFICE_LANGUAGE_ATTRIBUTE}]`)];
	const languages = new Set(editors.map((el) => el.getAttribute(OFFICE_LANGUAGE_ATTRIBUTE)));
	return languages.size === 1 ? ([...languages][0] ?? undefined) : undefined;
}

/** Marks overlays mounted outside the editor's root with its display language. */
export function setDisplayLanguage(
	language: string | undefined,
	...overlays: readonly Element[]
): void {
	if (!language) return;
	for (const overlay of overlays) overlay.setAttribute(OFFICE_LANGUAGE_ATTRIBUTE, language);
}
