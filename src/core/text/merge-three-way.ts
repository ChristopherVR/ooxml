import {
	byPlace,
	diffWords,
	extendsText,
	isInsertion,
	withEdits,
	wordClashes,
	wordsOf,
	type WordEdit,
} from './words';

export type TextMergeResult = { status: 'merged'; text: string } | { status: 'unresolved' };

const UNRESOLVED: TextMergeResult = { status: 'unresolved' };

function countWords(text: string): Map<string, number> {
	const counts = new Map<string, number>();
	for (const word of wordsOf(text)) counts.set(word, (counts.get(word) ?? 0) + 1);
	return counts;
}

/**
 * Combine the changes of two versions of one text in whole words. The result has no word that is in
 * none of the versions, and what both added is in it once. Unresolved where both changed one word
 * (or characters next to each other in a script without spaces) in different ways.
 */
export function mergeTextThreeWay(
	base: string,
	local: string,
	remote: string,
	options: { rejectInsertionTies?: boolean } = {},
): TextMergeResult {
	if (local === remote || base === remote) return { status: 'merged', text: local };
	if (base === local) return { status: 'merged', text: remote };
	if (Math.max(base.length, local.length, remote.length) > 1_000_000) return UNRESOLVED;
	const mine = diffWords(base, local);
	const theirs = diffWords(base, remote);
	// One emptied what the other added to.
	if (
		base.trim() &&
		!(local.trim() && remote.trim()) &&
		[...mine, ...theirs].some((edit) => edit.text.trim())
	)
		return UNRESOLVED;
	/** Whether an edit puts other words in the place of words. */
	const rewords = (edit: WordEdit): boolean =>
		wordsOf(edit.text).length > 0 && wordsOf(base.slice(edit.start, edit.end)).length > 0;

	const edits: WordEdit[] = [];
	const free = new Set<WordEdit>([...mine, ...theirs]);
	for (const { start, end, mine: a, theirs: b, kind, edits: settled } of wordClashes(
		base,
		mine,
		theirs,
	)) {
		// What either took out is gone.
		if (kind === 'removed') continue;
		const isMineLonger = a.length === b.length ? a > b : a.length > b.length;
		const [long, short] = isMineLonger ? [a, b] : [b, a];
		if (a !== b && !(kind === 'inserted' && extendsText(long, short))) return UNRESOLVED;
		edits.push({ start, end, text: long });
		for (const edit of settled) free.delete(edit);
	}
	edits.push(...free);
	// Concurrent insertions both survive; a deterministic text order breaks snapshot ties.
	edits.sort((a, b) => byPlace(a, b) || (a.text < b.text ? -1 : Number(a.text > b.text)));
	// Both put the same words in one place, and one of them others right beside it: two versions of
	// one phrase, of which the words that they share do not tell which to take.
	if (
		edits.some((edit, at) => {
			const last = edits[at - 1];
			return (
				last !== undefined &&
				free.has(last) !== free.has(edit) &&
				rewords(last) &&
				rewords(edit) &&
				wordsOf(base.slice(last.end, edit.start)).length === 0
			);
		})
	)
		return UNRESOLVED;
	// The same with words of the base between them, when most of the others are gone: what is left
	// does not make them changes to different things.
	let place = 0;
	let kept = '';
	for (const { start, end } of edits) {
		kept += `${base.slice(place, start)}\n`;
		place = Math.max(place, end);
	}
	kept += base.slice(place);
	if (
		edits.some((edit) => !free.has(edit) && rewords(edit)) &&
		edits.some((edit) => free.has(edit) && wordsOf(base.slice(edit.start, edit.end)).length > 0) &&
		wordsOf(kept).length * 2 < wordsOf(base).length
	)
		return UNRESOLVED;
	if (
		options.rejectInsertionTies &&
		edits.filter(isInsertion).some((edit, at, all) => edit.start === all[at - 1]?.start)
	)
		return UNRESOLVED;
	const text = withEdits(base, edits);
	const versions = [base, local, remote].map(countWords);
	// No word that none of the versions has, and none of them once too often.
	return [...countWords(text)].every(([word, times]) => {
		const [before, left, right] = versions.map((words) => words.get(word) ?? 0) as [
			number,
			number,
			number,
		];
		return times <= Math.max(left, right, left + right - before);
	})
		? { status: 'merged', text }
		: UNRESOLVED;
}
