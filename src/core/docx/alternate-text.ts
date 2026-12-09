// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Run content Word writes as `mc:AlternateContent` with text for older readers, such as an emoji
// (`w16se:symEx` in `mc:Choice`, the character itself as `w:t` in `mc:Fallback`). This editor
// understands none of those choices, so, as markup compatibility asks, it reads the fallback text;
// the writer keeps the source element while the run's text is still that text.
import { isElement, named, textContent, type XmlElement } from './xml';

const PICTURES = ['drawing', 'pict', 'object'];

/** The `w:t` elements of an `mc:AlternateContent`'s fallback, when that is all it holds. */
export function alternateFallbackText(element: XmlElement): XmlElement[] | undefined {
	if (element.localName !== 'AlternateContent') return undefined;
	const parts = Array.from(element.childNodes).filter(isElement);
	// A picture's choice is read by the drawing code instead.
	if (parts.some((part) => PICTURES.some((name) => part.getElementsByTagNameNS('*', name).length)))
		return undefined;
	const fallback = parts.find((part) => part.localName === 'Fallback');
	const texts = fallback ? Array.from(fallback.childNodes).filter(isElement) : [];
	return texts.length && texts.every((text) => named(text, 't')) ? texts : undefined;
}

/**
 * Whether the run's content is plain text and fallback text that together read `text`, so the
 * writer can leave it as it is.
 */
export function keepsAlternateText(run: XmlElement, text: string): boolean {
	let read = '';
	let alternate = false;
	for (const child of Array.from(run.childNodes).filter(isElement)) {
		if (named(child, 'rPr')) continue;
		const fallback = alternateFallbackText(child);
		if (fallback) {
			alternate = true;
			read += fallback.map((part) => textContent(part)).join('');
		} else if (named(child, 't')) read += textContent(child);
		else return false;
	}
	return alternate && read === text;
}
