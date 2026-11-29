// Review styling shared by the editor, Print Layout and PDF export. DOM-free.
import type { Revision } from './model-run';

export function inlineRevisionStyle(
	revision: Revision | undefined,
): { color: string; underline: true } | { color: string; strike: true } | undefined {
	if (!revision) return undefined;
	const kind = revision.kind;
	if (kind !== 'insert' && kind !== 'delete' && kind !== 'moveFrom' && kind !== 'moveTo')
		return undefined;
	const color = kind === 'moveFrom' || kind === 'moveTo' ? '#2e7d32' : authorColor(revision.author);
	return kind === 'insert' || kind === 'moveTo'
		? { color, underline: true }
		: { color, strike: true };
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
