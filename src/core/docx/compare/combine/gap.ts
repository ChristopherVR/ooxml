// What two reviewed copies have in common between two units of the text they started from: tracked
// insertions both copies hold (a third reviewer's, sent on with them), content one copy still
// shows as an insertion and the other has accepted, and the same content inserted twice.
import { diffKeys } from '../diff';
import { isAtomicRun, MARK_KEY, splitText } from '../tokens';
import type { CompareGranularity } from '../types';
import type { Entry } from './sides';

type Pair = [number, number];

/** A word, an object, a mark or a table, and the entries it is made of. */
interface Token {
	key: string;
	at: number[];
}

const isText = ({ item, state }: Entry): boolean =>
	item.kind === 'run' &&
	state !== 'point' &&
	!isAtomicRun(item.run) &&
	!(item.whole && state === 'extra');

/** The entries of `indices` read as one text, so a word that others typed into is still a word. */
function tokensOf(
	entries: readonly Entry[],
	indices: readonly number[],
	prefix: string,
	granularity: CompareGranularity,
): Token[] {
	const tokens: Token[] = [];
	const linkOf = (entry: Entry) => entry.key.slice(entry.text.length);
	for (let start = 0; start < indices.length;) {
		const entry = entries[indices[start]!]!;
		if (!isText(entry)) {
			tokens.push({ key: prefix + entry.key, at: [indices[start++]!] });
			continue;
		}
		const link = linkOf(entry);
		let text = '';
		let end = start;
		for (; end < indices.length; end++) {
			const next = entries[indices[end]!]!;
			if (!isText(next) || linkOf(next) !== link) break;
			text += next.text;
		}
		for (const part of splitText(text, granularity)) {
			tokens.push({ key: prefix + part + link, at: indices.slice(start, start + part.length) });
			start += part.length;
		}
		start = end;
	}
	return tokens;
}

/** `indices` by group, or none for an entry that takes no part. */
function grouped<T>(entries: readonly Entry[], groupOf: (entry: Entry) => T | undefined) {
	const groups = new Map<T, number[]>();
	for (const [index, entry] of entries.entries()) {
		const group = groupOf(entry);
		if (group === undefined) continue;
		const indices = groups.get(group);
		if (indices) indices.push(index);
		else groups.set(group, [index]);
	}
	return groups;
}

/** Entry pairs in the order of both copies; a pair that would cross an earlier one is dropped. */
function increasing(pairs: Pair[]): Pair[] {
	const result: Pair[] = [];
	for (const pair of pairs.sort((left, right) => left[0] - right[0]))
		if (pair[1] > (result.at(-1)?.[1] ?? -1)) result.push(pair);
	return result;
}

const unitPairs = (left: Token, right: Token): Pair[] =>
	left.at.length === right.at.length
		? left.at.map((index, offset): Pair => [index, right.at[offset]!])
		: [];

/** Insertions of one reviewer and time that both copies hold, whatever was done to them since. */
function sharedInsertions(
	a: readonly Entry[],
	b: readonly Entry[],
	granularity: CompareGranularity,
): Pair[] {
	const [left, right] = [a, b].map((entries) => grouped(entries, (entry) => entry.origin));
	const origins = [...left!.keys()].filter((origin) => right!.has(origin));
	if (!origins.length) return [];
	const tokens = (entries: readonly Entry[], groups: Map<string, number[]>) =>
		origins
			.flatMap((origin, index) =>
				tokensOf(entries, groups.get(origin)!, `${index}\u0000`, granularity),
			)
			.sort((one, other) => one.at[0]! - other.at[0]!);
	const [from, to] = [tokens(a, left!), tokens(b, right!)];
	return increasing(
		diffKeys(
			from.map((token) => token.key),
			to.map((token) => token.key),
		).flatMap((op) => (op.kind === 'equal' ? unitPairs(from[op.aIndex]!, to[op.bIndex]!) : [])),
	);
}

/** Runs of consecutive text of one state, and every mark and table on its own. */
function chunksOf(entries: readonly Entry[]): Token[] {
	const chunks: Token[] = [];
	for (const [index, entry] of entries.entries()) {
		const previous = entries[index - 1];
		const chunk = chunks.at(-1);
		if (
			chunk &&
			previous?.state === entry.state &&
			previous.item.kind === 'run' &&
			entry.item.kind !== 'table'
		) {
			chunk.key += entry.key;
			chunk.at.push(index);
		} else chunks.push({ key: entry.key, at: [index] });
	}
	return chunks;
}

/** The same content inserted on both sides, shown once. */
function sameContent(a: readonly Entry[], b: readonly Entry[]): Pair[] {
	const [left, right] = [chunksOf(a), chunksOf(b)];
	return diffKeys(
		left.map((chunk) => chunk.key),
		right.map((chunk) => chunk.key),
	).flatMap((op) => (op.kind === 'equal' ? unitPairs(left[op.aIndex]!, right[op.bIndex]!) : []));
}

const HAS_WORD = /[\p{L}\p{N}\uFFFC\u0001]/u;

/**
 * The words of `accepted`, text without tracking, that are an insertion in `inserted`. Each
 * inserted paragraph must have more than half of its words there: the few words two different
 * sentences share are no sign that one is the other.
 */
function acceptedTokens(accepted: Token[], inserted: Token[]): [Token, Token][] {
	const lines = new Map<Token, { words: number; found: number }>();
	let line = { words: 0, found: 0 };
	for (const token of inserted) {
		lines.set(token, line);
		if (HAS_WORD.test(token.key)) line.words++;
		if (token.key === MARK_KEY) line = { words: 0, found: 0 };
	}
	const pairs: [Token, Token][] = [];
	for (const op of diffKeys(
		accepted.map((token) => token.key),
		inserted.map((token) => token.key),
	)) {
		if (op.kind !== 'equal') continue;
		const token = inserted[op.bIndex]!;
		if (HAS_WORD.test(token.key)) lines.get(token)!.found++;
		pairs.push([accepted[op.aIndex]!, token]);
	}
	return pairs.filter(([, token]) => {
		const { words, found } = lines.get(token)!;
		return found * 2 > words;
	});
}

/** Text one copy tracks as an insertion and the other accepted, and perhaps edited since. */
function acceptedInOne(
	a: readonly Entry[],
	b: readonly Entry[],
	granularity: CompareGranularity,
): Pair[] {
	const tokens = (entries: readonly Entry[], state: Entry['state']) =>
		tokensOf(
			entries,
			entries.flatMap((entry, index) => (entry.state === state ? [index] : [])),
			'',
			granularity,
		);
	return increasing([
		...acceptedTokens(tokens(a, 'extra'), tokens(b, 'inserted')).flatMap(([left, right]) =>
			unitPairs(left, right),
		),
		...acceptedTokens(tokens(b, 'extra'), tokens(a, 'inserted')).flatMap(([right, left]) =>
			unitPairs(left, right),
		),
	]);
}

/** `pairs` with those `find` adds between them. */
function refined(
	a: readonly Entry[],
	b: readonly Entry[],
	pairs: Pair[],
	find: (a: readonly Entry[], b: readonly Entry[]) => Pair[],
): Pair[] {
	const result: Pair[] = [];
	let [i, j] = [0, 0];
	for (const pair of [...pairs, [a.length, b.length] as Pair]) {
		if (pair[0] > i && pair[1] > j)
			for (const [left, right] of find(a.slice(i, pair[0]), b.slice(j, pair[1])))
				result.push([i + left, j + right]);
		if (pair[0] < a.length) result.push(pair);
		[i, j] = [pair[0] + 1, pair[1] + 1];
	}
	return result;
}

/** The entries of two stretches that are the same content, as increasing index pairs. */
export function matchEntries(
	a: readonly Entry[],
	b: readonly Entry[],
	granularity: CompareGranularity,
): Pair[] {
	if (!a.length || !b.length) return [];
	const shared = sharedInsertions(a, b, granularity);
	const same = refined(a, b, shared, sameContent);
	return refined(a, b, same, (left, right) => acceptedInOne(left, right, granularity));
}
