import {
	extendsText,
	isInsertion,
	isUnspaced,
	withEdits,
	wordEdits,
	wordsOf,
	wordUnits,
	type WordEdit,
} from './words';

export type TextMergeResult = { status: 'merged'; text: string } | { status: 'unresolved' };

const UNRESOLVED: TextMergeResult = { status: 'unresolved' };
/** How much text beside a change is looked at for the word it touches. */
const CONTEXT = 80;

const byPlace = (a: WordEdit, b: WordEdit): number => a.start - b.start || a.end - b.end;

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
	const mine = wordEdits(base, local);
	const theirs = wordEdits(base, remote);
	// One emptied what the other added to.
	if (
		base.trim() &&
		!(local.trim() && remote.trim()) &&
		[...mine, ...theirs].some((edit) => edit.text.trim())
	)
		return UNRESOLVED;
	const versions = [base, local, remote].map(countWords);

	const old = (edit: WordEdit): string => base.slice(edit.start, edit.end);

	/** Whether the changes cannot each be made by itself. */
	const clash = (a: WordEdit, b: WordEdit): boolean => {
		if (a.start < b.end && b.start < a.end) return true;
		const [word] = wordsOf(a.text);
		if (isInsertion(a) && isInsertion(b)) {
			return (
				a.start === b.start &&
				((word && word === wordsOf(b.text)[0]) ||
					extendsText(a.text, b.text) ||
					extendsText(b.text, a.text) ||
					a.text === b.text)
			);
		}
		const [first, second] = [a, b].sort(byPlace) as [WordEdit, WordEdit];
		const between = base.slice(first.end, second.start);
		// Without spaces it cannot be told where a word ends: what is next to it may belong to it.
		const last = wordUnits(old(first) + first.text).at(-1)!;
		const next = wordUnits(second.text || old(second))[0]!;
		if ([...between].length < 2 && [last, next, between || next].every(isUnspaced)) return true;
		if (between) return false;
		// What one put in beside a word is in what the other made of that word.
		const made = countWords(first.text);
		if (
			(isInsertion(first) || isInsertion(second)) &&
			wordsOf(second.text).some((word) => made.has(word))
		)
			return true;
		// Side by side they run two words together. The context may have cut a long word.
		const before =
			wordUnits(base.slice(Math.max(0, first.start - CONTEXT), first.start)).at(-1) ?? '';
		const after = wordUnits(base.slice(second.end, second.end + CONTEXT))[0] ?? '';
		return (
			before.length < CONTEXT &&
			after.length < CONTEXT &&
			wordsOf(before + first.text + second.text + after).some(
				(word) => !versions.some((words) => words.has(word)),
			)
		);
	};

	const edits: WordEdit[] = [];
	/** The edits that only one made. */
	const single = new Set([...mine, ...theirs]);
	let i = 0;
	let j = 0;
	while (i < mine.length && j < theirs.length) {
		const [a, b] = [mine[i]!, theirs[j]!];
		if (!clash(a, b)) {
			if (byPlace(a, b) <= 0) i++;
			else j++;
			continue;
		}
		const ours = [mine[i++]!];
		const others = [theirs[j++]!];
		for (;;) {
			if (mine[i] && others.some((edit) => clash(mine[i]!, edit))) ours.push(mine[i++]!);
			else if (theirs[j] && ours.some((edit) => clash(theirs[j]!, edit))) others.push(theirs[j++]!);
			else break;
		}
		const all = [...ours, ...others];
		// What either took out is gone.
		if (!all.some((edit) => edit.text)) continue;
		const start = Math.min(a.start, b.start);
		const end = Math.max(ours.at(-1)!.end, others.at(-1)!.end);
		const [long, short] = [ours, others]
			.map((side) => withEdits(base, side, start, end))
			.sort((one, other) => other.length - one.length) as [string, string];
		if (long !== short && !(start === end && extendsText(long, short))) return UNRESOLVED;
		edits.push({ start, end, text: long });
		for (const edit of all) single.delete(edit);
	}
	edits.push(...single);
	// Concurrent insertions both survive; a deterministic text order breaks snapshot ties.
	edits.sort((a, b) => byPlace(a, b) || (a.text < b.text ? -1 : Number(a.text > b.text)));
	if (
		edits.some((edit, at) => {
			const last = edits[at - 1];
			if (!last) return false;
			// In this order, only of two insertions in one place.
			if (last.start === edit.end) return options.rejectInsertionTies;
			// Both put the same words in one place, and one of them others right beside it: two versions
			// of one phrase, of which the words that they share do not tell which to take.
			return (
				single.has(last) !== single.has(edit) &&
				[last.text, edit.text, old(last), old(edit)].every((text) => wordsOf(text)[0]) &&
				!wordsOf(base.slice(last.end, edit.start))[0]
			);
		})
	)
		return UNRESOLVED;
	const text = withEdits(base, edits);
	// No word that none of the versions has, and none of them once too often.
	for (const [word, times] of countWords(text)) {
		const [before, left, right] = versions.map((words) => words.get(word) ?? 0) as [
			number,
			number,
			number,
		];
		if (times > Math.max(left, right, left + right - before)) return UNRESOLVED;
	}
	return { status: 'merged', text };
}
