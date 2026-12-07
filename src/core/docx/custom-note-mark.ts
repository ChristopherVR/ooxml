import { parseOnOff } from './simple-types';
import { getW, named, type XmlElement } from './xml';
import type { TextRun } from './model';

/** The modeled shape is one flagged note reference followed by its same-run literal text. */
export function customNoteReference(content: readonly XmlElement[]): TextRun['noteReference'] {
	const [reference, ...mark] = content;
	if (!reference || mark.length === 0 || !mark.every((part) => named(part, 't'))) return undefined;
	const kind = named(reference, 'footnoteReference')
		? 'footnote'
		: named(reference, 'endnoteReference')
			? 'endnote'
			: undefined;
	const id = getW(reference, 'id');
	if (!kind || !id || parseOnOff(getW(reference, 'customMarkFollows')) !== true) return undefined;
	const customMark = mark.map((part) => part.textContent ?? '').join('');
	return customMark ? { kind, id, customMark } : undefined;
}
