import { fieldTokens } from './field-instruction';

/** The bookmark named by a page reference that displays only its target's page label. */
export function pageReferenceBookmark(instr: string): string | undefined {
	const [name, bookmark, ...switches] = fieldTokens(instr);
	if (
		name?.kind !== 'text' ||
		name.value.toUpperCase() !== 'PAGEREF' ||
		bookmark?.kind !== 'text' ||
		!bookmark.value
	)
		return undefined;
	for (let i = 0; i < switches.length; i++) {
		const token = switches[i]!;
		if (token.kind !== 'switch') return undefined;
		if (token.value === 'h') continue;
		if (token.value !== '*') return undefined;
		const format = switches[++i];
		if (format?.kind !== 'text' || format.value.toLowerCase() !== 'mergeformat') return undefined;
	}
	return bookmark.value.toLowerCase();
}
