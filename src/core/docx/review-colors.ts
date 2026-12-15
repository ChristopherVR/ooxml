// Review styling shared by the editor, Print Layout and PDF export. DOM-free.
import type { Revision } from './model-run';

/** The tracked change kinds drawn as inserted or deleted content. */
export type InlineRevisionKind = 'insert' | 'delete' | 'moveTo' | 'moveFrom';

/**
 * How All Markup draws content inside a tracked insertion, deletion or move: the author's colour
 * (green for a move), underlined when inserted and struck through when deleted. `revision` names
 * the kind, so a view can mark the content the way Draft view does (`dve-revision-insert` and
 * `dve-revision-delete`) instead of guessing from the decoration. `id` is the change's `w:id`
 * (`Revision.id`), the `data-revision-id` Draft view puts on the same text.
 */
export type InlineRevisionStyle =
	| { color: string; underline: true; revision: 'insert' | 'moveTo'; id: string }
	| { color: string; strike: true; revision: 'delete' | 'moveFrom'; id: string };

export function inlineRevisionStyle(
	revision: Revision | undefined,
): InlineRevisionStyle | undefined {
	if (!revision) return undefined;
	const kind = revision.kind;
	if (kind !== 'insert' && kind !== 'delete' && kind !== 'moveFrom' && kind !== 'moveTo')
		return undefined;
	const color = kind === 'moveFrom' || kind === 'moveTo' ? '#2e7d32' : authorColor(revision.author);
	return kind === 'insert' || kind === 'moveTo'
		? { color, underline: true, revision: kind, id: revision.id }
		: { color, strike: true, revision: kind, id: revision.id };
}

/** Stable, accessible palette for attributing tracked-change authors by name. */
const REVIEW_AUTHOR_PALETTE = [
	'#c2431f',
	'#1a73e8',
	'#188038',
	'#8430ce',
	'#b2103c',
	'#00838f',
	'#e37400',
	'#5b6bc0',
];
export function authorColor(author: string): string {
	let hash = 0;
	for (let i = 0; i < author.length; i++) hash = (hash * 31 + author.charCodeAt(i)) >>> 0;
	return REVIEW_AUTHOR_PALETTE[hash % REVIEW_AUTHOR_PALETTE.length] ?? '#c2431f';
}
