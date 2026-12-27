/**
 * Of a word that two people changed, one whole version stays (`rebaseTextSegments` in
 * collaboration-rebase-text.ts): never the letters of both.
 */

import {
	extendsText,
	isUnspaced,
	wordClashes,
	wordsOf,
	wordUnits,
	type WordEdit,
} from '../../../text/words';
import { changedWordAt, isSplitInto } from '../../../text/words-first';
import { type Char, EMPTY_RUN, INVISIBLE, lettersOf, textOf } from './collaboration-rebase-chars';

/** What was put in at one place, and whether it goes with what is before or after that place. */
export interface Added {
	items: Char[];
	/** The change that each of them belongs to, by its place in `Version.edits`. */
	by: number[];
	/** Of each. 0: the end of a changed word, 1: an insertion by itself, 2: the start of a changed word. */
	order: number[];
	/** Not to be run together with what is around it. */
	isApart?: boolean;
}

/** What one version did with some characters: what it kept of each, and what it added before it. */
export interface Changes {
	kept: (Char | undefined)[];
	added: Map<number, Added>;
}

/** A change in whole words, with what it put in. */
export interface VersionEdit extends WordEdit {
	items: readonly Char[];
}

/** What a version did with one paragraph of the base. */
export interface Part extends Changes {
	/** New paragraphs in front of this one. */
	before: Char[];
	gone: boolean;
	/** Something to read was put into it. */
	typed: boolean;
}

/** One version as the paragraphs of the base and what became of each. */
export interface Version {
	/** The last one only has `before`. */
	parts: Part[];
	/** Its changes in whole words, by their place in the whole base. */
	edits: VersionEdit[];
}

/** Where each paragraph starts in the whole text. */
export function startsOf(paragraphs: readonly Char[][]): number[] {
	let next = 0;
	return paragraphs.map((chars) => {
		const start = next;
		next += chars.length;
		return start;
	});
}

/** Whose word stays where both changed one, and what to do when that leaves out what was typed. */
export interface RebaseTextOptions {
	/** `local` when not given. With `isUndo` always `local`, and nothing is told. */
	wins?: 'local' | 'room';
	/** `room` is the state an undo or redo goes to, which takes nothing back that others changed. */
	isUndo?: boolean;
	onLost?: () => void;
}

const HOLDER = new RegExp(EMPTY_RUN, 'gu');
const withoutHolders = (text: string): string => text.replace(HOLDER, '');

/** Whether `next` has nothing that `old` does not have, but for spaces and paragraph ends. */
function isOnlyLess(old: string, next: string): boolean {
	const bare = (text: string) => text.replace(INVISIBLE, '').replace(/\s/gu, '');
	if (bare(old) === bare(next)) {
		return true;
	}
	const left = wordUnits(old);
	return wordUnits(next).every((unit) => {
		const at = left.indexOf(unit);
		return bare(unit) === '' || (at >= 0 && left.splice(at, 1).length === 1);
	});
}

/**
 * The words an edit put in the place of one word, or beside it, that are not that word changed but
 * more of them (`changedWordAt`): those before it and those after it. They do not go with a version
 * that is taken back.
 */
function extraWordsOf(old: string, { items, text }: VersionEdit): [Char[], Char[]] {
	const [was, now] = [wordsOf(old), wordsOf(text)];
	if (now.length <= was.length || [...text].some(isUnspaced)) {
		return [[], []];
	}
	if (was.some((word) => isSplitInto(word, now))) {
		return [[], []];
	}
	// Of several words it cannot be told either.
	const changed = was.length === 1 ? changedWordAt(was[0]!, now) : -1;
	/** With the signs that are part of it, and without the spaces around it. */
	const part = (from: number, to: number): Char[] => {
		const found = text.slice(from, to);
		return items.slice(from + found.search(/\S|$/u), from + found.trimEnd().length);
	};
	if (changed < 0) {
		return [[], part(0, text.length)];
	}
	let end = 0;
	for (const word of now.slice(0, changed + 1)) {
		end = text.indexOf(word, end) + word.length;
	}
	const start = text.slice(0, end - now[changed]!.length).search(/\S*$/u);
	const next = end + text.slice(end).search(/\s|$/u);
	return [part(0, start), part(next, text.length)];
}

/** One whole version stays of each word that both changed: the other's change to it is taken back. */
export function settleWords(
	old: readonly Char[][],
	mine: Version,
	theirs: Version,
	{ wins = 'local', isUndo = false, onLost }: RebaseTextOptions,
): void {
	const starts = startsOf(old);
	const takeBack = ({ parts, edits: all }: Version, edits: readonly VersionEdit[]): void => {
		for (const edit of edits) {
			const [{ start, end }, number] = [edit, all.indexOf(edit)];
			let index = 0;
			while (index + 1 < starts.length && starts[index + 1]! <= start) {
				index++;
			}
			for (; index < old.length && starts[index]! <= end; index++) {
				const { kept, added } = parts[index]!;
				for (let at = Math.max(start - starts[index]!, 0); at <= end - starts[index]!; at++) {
					if (at >= old[index]!.length) {
						break;
					}
					const item = added.get(at);
					if (item) {
						const stays = (_: unknown, place: number) => item.by[place] !== number;
						const [items, by] = [item.items.filter(stays), item.by.filter(stays)];
						const order = item.order.filter(stays);
						added.delete(at);
						if (items.length > 0) {
							added.set(at, { ...item, items, by, order });
						}
					}
					if (at < end - starts[index]!) {
						kept[at] = old[index]![at];
					}
				}
			}
		}
	};
	const base = textOf(old.flat());
	/** The holder of an empty paragraph is not a word: the first typing in one is an insertion. */
	const wordsOnly = ({ edits }: Version): WordEdit[] =>
		edits.map(({ start, end, text }) => {
			let [from, to] = [start, end];
			while (from < to && base[to - 1] === EMPTY_RUN) {
				to--;
			}
			while (from < to && base[from] === EMPTY_RUN) {
				from++;
			}
			return { start: from, end: to, text: withoutHolders(text) };
		});
	const [own, other] = [wordsOnly(mine), wordsOnly(theirs)];
	if (!isUndo) {
		// Typing also stays in a paragraph that the other cleared, with the words around it.
		old.forEach((chars, index) => {
			const [from, letters] = [starts[index]!, lettersOf(chars)];
			const within = ({ start, end }: WordEdit) => start >= from && end < from + chars.length;
			for (const [version, edits, typing] of [
				[mine, own, theirs],
				[theirs, other, mine],
			] as const) {
				const { gone, typed, kept } = version.parts[index]!;
				const isCleared =
					letters.trim() !== '' &&
					!gone &&
					!typed &&
					!kept.some((item) => item && lettersOf([item]).trim());
				if (isCleared && typing.parts[index]!.typed) {
					edits.forEach((edit, at) => {
						if (within(edit)) {
							takeBack(version, [version.edits[at]!]);
							// Not a change any more.
							Object.assign(edit, { end: edit.start, text: '' });
						}
					});
				}
			}
		});
	}
	/** Puts words back in at a place of the whole base. */
	const putIn = ({ parts }: Version, place: number, items: Char[]): void => {
		const index = starts.filter((start) => start <= place).length - 1;
		const { added } = parts[index]!;
		const before = added.get(place - starts[index]!);
		const isJoined = before && runTogether(textOf(before.items), textOf(items));
		const more = isJoined ? [{ ...items[0]!, char: ' ' }, ...items] : items;
		added.set(place - starts[index]!, {
			items: [...(before?.items ?? []), ...more],
			by: [...(before?.by ?? []), ...more.map(() => -1)],
			order: [...(before?.order ?? []), ...more.map(() => before?.order.at(-1) ?? 1)],
			isApart: true,
		});
	};
	/** Whether a version of a word went that way, and not only words that could stay. */
	const takeBackWords = (
		version: Version,
		edits: readonly VersionEdit[],
		winner: { start: number; end: number; text: string },
	) => {
		const known = wordsOf(winner.text);
		let isLost = false;
		takeBack(version, edits);
		for (const edit of edits) {
			const [before, after] = extraWordsOf(base.slice(edit.start, edit.end), edit).map((items) =>
				wordsOf(textOf(items)).every((word) => known.includes(word)) ? [] : items,
			) as [Char[], Char[]];
			if (before.length > 0) {
				putIn(version, winner.start, before);
			}
			if (after.length > 0) {
				// Not in the next paragraph, which may be gone.
				const isEnd = winner.end > winner.start && starts.includes(winner.end);
				putIn(version, isEnd ? winner.end - 1 : winner.end, after);
			}
			const stays = wordsOf(textOf([...before, ...after])).length;
			isLost ||= stays < wordsOf(edit.text).length || (stays === 0 && edit.text.trim() !== '');
		}
		return isLost;
	};
	const isChange = (edit: WordEdit) => edit.end > edit.start || edit.text !== '';
	const pick = (version: Version, edits: readonly WordEdit[]) => {
		const kept = version.edits.filter((_edit, at) => isChange(edits[at]!));
		return [edits.filter(isChange), kept] as const;
	};
	const [[ownWords, ownEdits], [otherWords, otherEdits]] = [pick(mine, own), pick(theirs, other)];
	for (const clash of wordClashes(base, ownWords, otherWords)) {
		const [a, b] = [withoutHolders(clash.mine), withoutHolders(clash.theirs)];
		const was = withoutHolders(base.slice(clash.start, clash.end));
		const dropMine = () =>
			takeBack(
				mine,
				ownEdits.filter((_edit, at) => clash.edits.includes(ownWords[at]!)),
			);
		const dropTheirs = () =>
			takeBack(
				theirs,
				otherEdits.filter((_edit, at) => clash.edits.includes(otherWords[at]!)),
			);
		if (clash.kind === 'removed') {
			continue;
		}
		if (a === b) {
			dropMine();
		} else if (clash.kind === 'inserted') {
			// Two different ones both stay, also when they start alike.
			if (extendsText(a, b)) {
				dropTheirs();
			} else if (extendsText(b, a)) {
				dropMine();
			}
		} else if (isUndo) {
			dropTheirs();
		} else {
			const [isMineLess, isTheirsLess] = [isOnlyLess(was, a), isOnlyLess(was, b)];
			// Something typed stays before something only taken out.
			const isMine = isMineLess === isTheirsLess ? wins === 'local' : isTheirsLess;
			const [version, edits, words] = isMine
				? ([theirs, otherEdits, otherWords] as const)
				: ([mine, ownEdits, ownWords] as const);
			const losing = edits.filter((_edit, at) => clash.edits.includes(words[at]!));
			const isLost = takeBackWords(version, losing, { ...clash, text: isMine ? a : b });
			if (isLost && !isMineLess && !isTheirsLess) {
				onLost?.();
			}
		}
	}
}

const WORD_END = /[\p{L}\p{N}%\p{Sc}]$/u;
const WORD_START = /^[\p{L}\p{N}\p{Sc}]/u;

/** Whether two texts put one after the other make one word, or other words, of the last and the first. */
export function runTogether(before: string, after: string): boolean {
	const [end, start] = [before.slice(-80), after.slice(0, 80)];
	const isApart =
		/\s$/u.test(end) ||
		/^\s/u.test(start) ||
		(isUnspaced(end.slice(-1)) && isUnspaced(start.charAt(0)));
	return (
		!isApart &&
		((WORD_END.test(end) && WORD_START.test(start)) ||
			wordUnits(end + start).join('\n') !== [...wordUnits(end), ...wordUnits(start)].join('\n'))
	);
}
