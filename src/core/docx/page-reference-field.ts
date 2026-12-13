import { fieldTokens } from './field-instruction';

/** A page reference the layout can show: its bookmark (lower case) and whether `\p` is set. */
export interface PageReference {
	bookmark: string;
	/** `\p`: "above" or "below" on the bookmark's page, else "on page N". */
	relative: boolean;
}

/** The page reference of a PAGEREF field with `\h`, `\p` and `\* MERGEFORMAT` switches only. */
export function pageReference(instr: string): PageReference | undefined {
	const [name, bookmark, ...switches] = fieldTokens(instr);
	if (
		name?.kind !== 'text' ||
		name.value.toUpperCase() !== 'PAGEREF' ||
		bookmark?.kind !== 'text' ||
		!bookmark.value
	)
		return undefined;
	let relative = false;
	for (let i = 0; i < switches.length; i++) {
		const token = switches[i]!;
		if (token.kind !== 'switch') return undefined;
		if (token.value === 'h') continue;
		if (token.value === 'p') {
			relative = true;
			continue;
		}
		if (token.value !== '*') return undefined;
		const format = switches[++i];
		if (format?.kind !== 'text' || format.value.toLowerCase() !== 'mergeformat') return undefined;
	}
	return { bookmark: bookmark.value.toLowerCase(), relative };
}

/** The bookmark named by a page reference that displays only its target's page label. */
export function pageReferenceBookmark(instr: string): string | undefined {
	const reference = pageReference(instr);
	return reference && !reference.relative ? reference.bookmark : undefined;
}

/**
 * The key of a `\p` page reference's result in the layout's page reference results: the field's
 * paragraph and first run, which no bookmark name (lower case, without NUL) can equal.
 */
export const relativePageReferenceKey = (paragraphId: string, from: number): string =>
	`\u0000${paragraphId}\u0000${from}`;

/** What a `\p` page reference shows, from where it and its bookmark fall. */
export function relativePageReferenceText(
	field: { page: number; order: number; offset: number },
	target: { page: number; order: number; offset: number; label: string },
): string {
	if (field.page !== target.page) return `on page ${target.label}`;
	const before =
		target.order < field.order || (target.order === field.order && target.offset <= field.offset);
	return before ? 'above' : 'below';
}
