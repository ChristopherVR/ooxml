import { diffWords, editsOf, extendsText, wordClashes, wordsOf, type WordEdit } from './words';

export type TextMergeResult = { status: 'merged'; text: string } | { status: 'unresolved' };

const UNRESOLVED: TextMergeResult = { status: 'unresolved' };

/** Whether `text` has no word that none of the versions has, and none of them once too often. */
function isMadeOf(text: string, base: string, local: string, remote: string): boolean {
	const count = (value: string) => {
		const counts = new Map<string, number>();
		for (const word of wordsOf(value)) counts.set(word, (counts.get(word) ?? 0) + 1);
		return counts;
	};
	const [before, left, right] = [base, local, remote].map(count);
	return [...count(text)].every(([word, times]) => {
		const [a, b] = [left!.get(word) ?? 0, right!.get(word) ?? 0];
		return times <= Math.max(a, b, a + b - (before!.get(word) ?? 0));
	});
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
	const mine = editsOf(diffWords(base, local));
	const theirs = editsOf(diffWords(base, remote));
	// One emptied what the other added to.
	if ([local, remote].some((text) => text.trim() === '') && base.trim() !== '') {
		const added = [...mine, ...theirs].some((edit) => edit.text.trim() !== '');
		if (added) return UNRESOLVED;
	}
	const edits: WordEdit[] = [];
	const settled = new Set<WordEdit>();
	for (const clash of wordClashes(base, mine, theirs)) {
		const { start, end, mine: a, theirs: b, kind } = clash;
		// What either took out is gone.
		if (kind === 'removed') continue;
		const longer = a.length >= b.length ? a : b;
		if (a !== b && !(kind === 'inserted' && extendsText(longer, longer === a ? b : a)))
			return UNRESOLVED;
		edits.push({ start, end, text: longer });
		for (const edit of [...mine.slice(...clash.mineEdits), ...theirs.slice(...clash.theirsEdits)])
			settled.add(edit);
	}
	edits.push(...[...mine, ...theirs].filter((edit) => !settled.has(edit)));
	// Concurrent insertions both survive; a deterministic text order breaks snapshot ties.
	edits.sort(
		(a, b) =>
			a.start - b.start || a.end - b.end || (a.text < b.text ? -1 : a.text > b.text ? 1 : 0),
	);
	let [text, cursor] = ['', 0];
	for (const [at, edit] of edits.entries()) {
		const previous = edits[at - 1];
		const isTie = previous?.start === edit.start && previous.end === edit.end;
		if (options.rejectInsertionTies && isTie && edit.start === edit.end) return UNRESOLVED;
		text += base.slice(cursor, edit.start) + edit.text;
		cursor = Math.max(cursor, edit.end);
	}
	text += base.slice(cursor);
	return isMadeOf(text, base, local, remote) ? { status: 'merged', text } : UNRESOLVED;
}
