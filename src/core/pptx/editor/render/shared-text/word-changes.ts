/**
 * word-changes.ts: what one page did to the words of a text in one transaction, and the words it
 * therefore writes again as a whole (see word-notes.ts).
 */
import { changedWordAt, isSplitInto } from '../../../../text/words-first';
import type { GapIds } from './gap-ids';
import type { NoteKind, WordNote } from './word-notes';
import { wordStarts } from './words-ahead';
import {
	type GoneRange,
	goneRangesOf,
	isLetter,
	isWithin,
	type Range,
	rangesOf,
	type Unit,
	type Word,
	wordsAt,
} from './text-units';

/** A word to be written again: all its letters, as places in the list of units. */
export interface Rewrite {
	readonly word: Word;
	readonly targets: readonly Range[];
}

export interface WordChanges {
	readonly rewrites: readonly Rewrite[];
	readonly notes: readonly { kind: NoteKind; range: Range; targets: readonly Range[] }[];
	/** Letters typed in front of a word that may still become a word of their own. */
	readonly edge: Edge | undefined;
	/** What is gone without anything else in its place. */
	readonly deleted: readonly GoneRange[];
	/** The same from between two words that are one now. */
	readonly joined: readonly GoneRange[];
}

export interface Edge {
	readonly range: Range;
	readonly targets: readonly Range[];
}

export interface WordContext {
	/** This page's id. */
	readonly own: number;
	/** The notes about this text. */
	readonly noted: readonly WordNote[];
	/**
	 * Letter by letter in an open editor, where letters in front of a word are often the start of
	 * another one.
	 */
	readonly isTyping: boolean;
	readonly members: ReadonlySet<number>;
	readonly gaps: GapIds;
}

export function wordChanges(
	units: readonly Unit[],
	{ own, noted, isTyping, members, gaps }: WordContext,
): WordChanges {
	const before: number[] = [];
	const after: number[] = [];
	units.forEach((unit, place) => {
		if (unit.isGone || (unit.alive && !unit.isNew)) {
			before.push(place);
		}
		if (unit.alive) {
			after.push(place);
		}
	});
	const starts = wordStarts(units, noted, members, gaps);
	const old = wordsAt(units, before, starts);
	const wordOf = new Map(old.flatMap((word) => word.at.map((place) => [place, word] as const)));
	const letters = (word: Word): Unit[] => word.at.map((place) => units[place]!);
	const rewrites: Rewrite[] = [];
	const notes: { kind: NoteKind; range: Range; targets: readonly Range[] }[] = [];
	const replaced = new Set<Word>();
	let edge: Edge | undefined;
	const now = wordsAt(units, after, starts);
	const extra = extraWords(units, now, wordOf);
	for (const word of now) {
		const places = word.at;
		const typed = places.filter((place) => units[place]!.isNew);
		const kept = places.filter((place) => !units[place]!.isNew);
		const was = [...new Set(kept.flatMap((place) => wordOf.get(place) ?? []))];
		if (typed.length === 0 && was.length === 1 && was[0]!.at.length === kept.length) {
			continue;
		}
		if (extra.has(word)) {
			continue;
		}
		// No letter came or went, only what is between words. A space often goes on its own before a
		// break is put there: that did not make one word of the two, nor two of one.
		const isWhole = was.every((item) => letters(item).every(({ alive }) => alive));
		if (typed.length === 0 && was.length > 0 && isWhole) {
			continue;
		}
		// A sign in front of it can have been typed first.
		const isSign = (unit: Unit): boolean => unit.client === own && !isLetter(unit);
		if (was.length === 0 && kept.every((place) => isSign(units[place]!))) {
			const around = goneAround(units, word, wordOf, replaced);
			// Written in the place of several words, it is one of them changed, and the others are gone.
			const texts = around.map(({ text }) => text);
			const at = changedWordAt(word.text, texts);
			const isOne = around.length < 2 || isSplitInto(word.text, texts);
			const gone = isOne ? around : around.slice(at, at < 0 ? 0 : at + 1);
			let targets: readonly Range[] = rangesOf(gone.flatMap(letters));
			gone.forEach((item) => replaced.add(item));
			if (around.length === 0) {
				targets = deletedBefore(units, word, own, noted);
			}
			if (targets.length > 0) {
				const range = rangesOf(places.map((place) => units[place]!))[0]!;
				notes.push({ kind: 'changed', range, targets });
			}
			continue;
		}
		// The note about a word of this page's own is good for as long as one of its letters lives.
		const keepsNote = !noted.some(
			(note) =>
				note.client === own &&
				note.length > 0 &&
				was.some((item) => letters(item).some((unit) => isWithin(note, unit))) &&
				!units.some((unit) => unit.alive && isWithin(note, unit)),
		);
		const isOwn = kept.every((place) => units[place]!.client === own) && keepsNote;
		const isNoted = (unit: Unit): boolean =>
			noted.some((note) => note.kind !== 'edge' && isWithin(note, unit));
		if (isOwn && !was.some((item) => letters(item).some(isNoted))) {
			continue;
		}
		const targets = rangesOf(was.flatMap(letters));
		if (
			isTyping &&
			typed.length > 0 &&
			was.length === 1 &&
			was[0]!.at.length === kept.length &&
			typed.at(-1)! < kept[0]!
		) {
			edge = { range: rangesOf(typed.map((place) => units[place]!))[0]!, targets };
			continue;
		}
		if (isOwn) {
			continue;
		}
		was.forEach((item) => replaced.add(item));
		rewrites.push({ word, targets });
	}
	return { rewrites, notes, edge, ...goneFrom(units, wordOf, replaced) };
}

/**
 * Of several words written at once in the place of one, those that are not that word changed. When
 * it cannot be told which one is, all: then the old word is just gone, and nothing that was written
 * is lost to somebody else's version of it.
 */
function extraWords(
	units: readonly Unit[],
	words: readonly Word[],
	wordOf: ReadonlyMap<number, Word>,
): ReadonlySet<Word> {
	const extra = new Set<Word>();
	const isNew = (from: number, to: number): boolean =>
		units.slice(from, to + 1).every((unit) => !unit.alive || unit.isNew);
	for (let first = 0; first < words.length; first++) {
		const start = words[first]!.at[0]!;
		let last = first;
		if (!isNew(start, words[first]!.at.at(-1)!)) {
			continue;
		}
		while (words[last + 1] && isNew(words[last]!.at[0]!, words[last + 1]!.at.at(-1)!)) {
			last++;
		}
		const group = words.slice(first, last + 1);
		first = last;
		if (group.length === 1) {
			continue;
		}
		const none: ReadonlySet<Word> = new Set();
		const gone = [...new Set(group.flatMap((word) => goneAround(units, word, wordOf, none)))];
		const texts = group.map(({ text }) => text);
		if (gone.length === 1 && !isSplitInto(gone[0]!.text, texts)) {
			const changed = changedWordAt(gone[0]!.text, texts);
			group.forEach((word, at) => at !== changed && extra.add(word));
		}
	}
	return extra;
}

/** The words that went at the place of `word`, all of them. */
export function goneAround(
	units: readonly Unit[],
	word: Word,
	wordOf: ReadonlyMap<number, Word>,
	replaced: ReadonlySet<Word>,
): Word[] {
	const found = new Set<Word>();
	for (const [from, step] of [
		[word.at[0]!, -1],
		...word.at.map((place) => [place, 1] as const),
	] as const) {
		for (let place = from + step; units[place] && !units[place]!.alive; place += step) {
			const gone = units[place]!.isGone ? wordOf.get(place) : undefined;
			if (gone && !replaced.has(gone) && gone.at.every((at) => units[at]!.isGone)) {
				found.add(gone);
			}
		}
	}
	return [...found];
}

/**
 * What is gone, with the spaces and paragraph ends: words on both sides of one may be brought
 * together by it. Not the words that were `replaced`, or the letters of one that is still there.
 */
export function goneFrom(
	units: readonly Unit[],
	wordOf: ReadonlyMap<number, Word>,
	replaced: ReadonlySet<Word>,
): Pick<WordChanges, 'deleted' | 'joined'> {
	const [deleted, joined]: Unit[][] = [[], []];
	let last: Unit | undefined;
	let gone: Unit[] = [];
	units.forEach((unit, place) => {
		if (unit.isGone) {
			const word = wordOf.get(place);
			if (!word || (!replaced.has(word) && word.at.every((at) => units[at]!.isGone))) {
				gone.push(unit);
			}
		} else if (unit.alive) {
			(isLetter(last) && isLetter(unit) ? joined : deleted)!.push(...gone);
			[last, gone] = [unit, []];
		}
	});
	deleted!.push(...gone);
	return { deleted: goneRangesOf(deleted!), joined: goneRangesOf(joined!) };
}

/**
 * The notes of this page's own that say two words are one, where it now put a break, a space or a
 * sign between them after all.
 */
export function partedAgain(
	units: readonly Unit[],
	own: number,
	noted: readonly WordNote[],
): WordNote[] {
	const joined = noted.filter(({ kind, client }) => kind === 'joined' && client === own);
	const between = new Set<Unit>();
	units.forEach((unit, at) => {
		if (joined.length === 0 || !unit.isNew || !unit.alive || isLetter(unit)) {
			return;
		}
		for (const step of [-1, 1]) {
			for (let place = at + step; units[place] && !units[place]!.alive; place += step) {
				between.add(units[place]!);
			}
		}
	});
	return joined.filter(({ targets }) =>
		[...between].some((unit) => targets.some((range) => range.isGap && isWithin(range, unit))),
	);
}

/** What this page deleted just where `word` was typed: selected and deleted, then typed again. */
function deletedBefore(
	units: readonly Unit[],
	word: Word,
	own: number,
	noted: readonly WordNote[],
): readonly Range[] {
	const mine = noted.filter(({ kind, client }) => kind === 'deleted' && client === own);
	for (const [from, step] of [
		[word.at[0]!, -1],
		[word.at.at(-1)!, 1],
	] as const) {
		for (let place = from + step; units[place]; place += step) {
			const { alive, client, char } = units[place]!;
			if (alive && (client !== own || isLetter(units[place]) || /\s/u.test(char))) {
				break;
			}
			for (const { targets } of mine) {
				const target = targets.find(
					({ isGap, ...range }) => !isGap && isWithin(range, units[place]!),
				);
				if (target) {
					return [target];
				}
			}
		}
	}
	return [];
}
