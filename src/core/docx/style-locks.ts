// Which styles "Limit formatting to a selection of styles" locks: `w:locked` on a style
// (ECMA-376 Part 1, 17.7.4.5), or for a built-in style the document does not define, in its latent
// style table (17.7.4.8 and `w:defLockedState`).
import {
	latentStyleChoices,
	latentStyleLocked,
	latentWithLocks,
	withMetadata,
} from './builtin-styles';
import type { DocumentProtection } from './form-field-model';
import type { LatentStyles } from './latent-styles';
import type { DocumentModel } from './model';
import type { ParagraphStyleDefinition } from './model-paragraph';
import type { CharacterStyleDefinition } from './run-style-model';

/** The model parts that say whether a style is locked, and which style follows one. */
export interface StyleLockSource {
	protection?: DocumentProtection;
	paragraphStyles?: { styles: Record<string, ParagraphStyleDefinition> };
	characterStyles?: { styles: Record<string, CharacterStyleDefinition> };
	latentStyles?: LatentStyles;
}

/** What formatting protection asks about styles. */
export interface StyleLocks {
	locked(styleId: string): boolean;
	/** The style of the paragraph after one in this style. */
	next?(styleId: string): string | undefined;
}

/** Whether formatting protection is enforced (it is independent of the editing restriction). */
export const formattingRestricted = (protection: DocumentProtection | undefined): boolean =>
	Boolean(protection?.enforced && protection.formatting);

/** Whether style `id` is locked: its own `w:locked`, or for an undefined built-in, the latent table's. */
export function isStyleLocked(source: StyleLockSource, id: string): boolean {
	const own = source.paragraphStyles?.styles[id] ?? source.characterStyles?.styles[id];
	return own ? own.locked === true : latentStyleLocked(source.latentStyles, id);
}

export const styleLocks = (source: StyleLockSource): StyleLocks => ({
	locked: (id) => isStyleLocked(source, id),
	next: (id) => source.paragraphStyles?.styles[id]?.next,
});

function offered<T extends { id: string }>(
	source: StyleLockSource,
	styles: Record<string, T> | undefined,
): T[] {
	const list = Object.values(styles ?? {});
	return formattingRestricted(source.protection)
		? list.filter((style) => !isStyleLocked(source, style.id))
		: list;
}
/** The document's paragraph styles the user may apply: formatting protection leaves out locked ones. */
export const allowedParagraphStyles = (source: StyleLockSource): ParagraphStyleDefinition[] =>
	offered(source, source.paragraphStyles?.styles);
/** The document's character styles the user may apply, like {@link allowedParagraphStyles}. */
export const allowedCharacterStyles = (source: StyleLockSource): CharacterStyleDefinition[] =>
	offered(source, source.characterStyles?.styles).filter((style) => style.type === 'character');

/** A style formatting protection can lock, and whether it is locked. */
export interface StyleLockChoice {
	id: string;
	name: string;
	locked: boolean;
}

type StyleParts = Pick<
	DocumentModel,
	'paragraphStyles' | 'characterStyles' | 'latentStyles' | 'protection'
>;

/** The styles to choose the allowed ones from: the document's, and the built-in ones Word lists. */
export function styleLockChoices(source: StyleParts): StyleLockChoice[] {
	const choices = new Map<string, StyleLockChoice>();
	const { protection: _protection, ...unprotected } = source;
	for (const { id, name, hidden } of [
		...Object.values(source.paragraphStyles?.styles ?? {}),
		...Object.values(source.characterStyles?.styles ?? {}).filter(
			({ type }) => type === 'character',
		),
		...latentStyleChoices(unprotected, source.latentStyles),
	])
		if (!hidden && !choices.has(id))
			choices.set(id, { id, name: name ?? id, locked: isStyleLocked(source, id) });
	return [...choices.values()].sort((a, b) => a.name.localeCompare(b.name));
}

/** The style parts of `source` with each style of `locks` locked or unlocked, as Word saves it. */
export function withStyleLocks<T extends StyleParts>(
	source: T,
	locks: ReadonlyMap<string, boolean>,
): T {
	let next = source;
	const latent = new Map<string, boolean>();
	for (const [id, locked] of locks) {
		if (isStyleLocked(source, id) === locked) continue;
		if (source.paragraphStyles?.styles[id] ?? source.characterStyles?.styles[id])
			next = withMetadata(next, id, { locked });
		else latent.set(id, locked);
	}
	return latent.size
		? { ...next, latentStyles: latentWithLocks(source.latentStyles, latent) }
		: next;
}
