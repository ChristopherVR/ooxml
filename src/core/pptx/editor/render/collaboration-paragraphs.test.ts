/** Two people add, take out and edit paragraphs next to each other: none may be torn apart. */
import { expect, it } from 'vitest';
import * as Y from 'yjs';

import type { PptxSlide } from '../../index';
import { rebaseSlides } from './collaboration-rebase';
import { encodeSegmentsToDelta } from './collaboration-text-codec';
import type { YTextEditableLike } from './collaboration-text-merge';
import { mergeDeltaIntoYText } from './collaboration-text-merge';

const segmentsOf = (paragraphs: readonly string[]) =>
	paragraphs.flatMap((text, index) => [
		...(index > 0 ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
		{ text, style: {} },
	]);
const deck = (paragraphs: readonly string[]): PptxSlide[] =>
	[
		{
			id: 's',
			elements: [
				{
					id: 'a',
					type: 'text',
					text: paragraphs.join('\n'),
					textSegments: segmentsOf(paragraphs),
				},
			],
		},
	] as unknown as PptxSlide[];

/** One person edited while the other's change was on its way. */
function rebased(base: string[], local: string[], room: string[]): string[] {
	const [merged] = rebaseSlides(deck(base), deck(local), deck(room));
	return (merged!.elements[0] as unknown as { text: string }).text.split('\n');
}

/** Both wrote to the room before either saw the other. */
function atOnce(base: string[], local: string[], room: string[]): string[] {
	const docs = [new Y.Doc(), new Y.Doc()] as const;
	const texts = docs.map((doc) => doc.getText('t') as unknown as YTextEditableLike);
	mergeDeltaIntoYText(texts[0]!, encodeSegmentsToDelta(segmentsOf(base)));
	Y.applyUpdate(docs[1], Y.encodeStateAsUpdate(docs[0]));
	[local, room].forEach((next, index) => {
		docs[index]!.transact(() => {
			expect(
				mergeDeltaIntoYText(texts[index]!, encodeSegmentsToDelta(segmentsOf(next))),
			).toBeTruthy();
		});
		expect(texts[index]!.toString().replaceAll('\u200B', '')).toBe(next.join('\n'));
	});
	Y.applyUpdate(docs[1], Y.encodeStateAsUpdate(docs[0]));
	Y.applyUpdate(docs[0], Y.encodeStateAsUpdate(docs[1]));
	expect(texts[0]!.toString()).toBe(texts[1]!.toString());
	return texts[0]!.toString().replaceAll('\u200B', '').split('\n');
}

it.each<[string, string[], string[], string[], string[]]>([
	[
		'one added after one taken out',
		['one', 'two', 'three'],
		['one', 'two', 'new', 'three'],
		['one', 'three'],
		['one', 'new', 'three'],
	],
	[
		'one added before the last',
		['a', 'b', 'tea'],
		['a', 'b', 'two', 'tea'],
		['a', 'tea'],
		['a', 'two', 'tea'],
	],
	[
		'one split, one taken out',
		['one', 'two', 'three'],
		['on', 'e', 'two', 'three'],
		['one', 'three'],
		['on', 'e', 'three'],
	],
	[
		'one taken out, one much like it added',
		['Revenue grew 5% in Q1', 'Revenue grew 7% in Q2'],
		['Revenue grew 7% in Q2', 'Revenue grew 9% in Q3'],
		['Revenue grew 5% in Q1', 'Revenue grew 8% in Q2'],
		['Revenue grew 8% in Q2', 'Revenue grew 9% in Q3'],
	],
])('keeps paragraphs whole: %s', (_name, base, local, room, expected) => {
	for (const merge of [rebased, atOnce]) {
		expect(merge(base, local, room)).toStrictEqual(expected);
		expect(merge(base, room, local)).toStrictEqual(expected);
	}
});

it.each<[string, string[], string[], string[], string[]]>([
	[
		'a paragraph taken out while someone types in it stays',
		['one', 'two', 'three'],
		['one', 'three'],
		['one', 'two!', 'three'],
		['one', 'two!', 'three'],
	],
	[
		'a split keeps typing on its side',
		['hello world'],
		['hello', ' world'],
		['hello world!'],
		['hello', ' world!'],
	],
	[
		'two joined, one of them taken out',
		['one', 'two', 'three', 'four'],
		['one', 'twothree', 'four'],
		['one', 'two', 'four'],
		['one', 'two', 'four'],
	],
	[
		'two joined, one added between them',
		['one', 'two', 'three'],
		['one', 'twothree'],
		['one', 'two', 'new', 'three'],
		['one', 'two', 'new', 'three'],
	],
	[
		'the last taken out, one added before it',
		['one', 'two'],
		['one'],
		['one', 'new', 'two'],
		['one', 'new'],
	],
	[
		'the last taken out, one added after it',
		['one', 'two'],
		['one'],
		['one', 'two', 'new'],
		['one', 'new'],
	],
	[
		'one that both typed at the end of, while one broke it there',
		['abc one'],
		['abc one more'],
		['start of abc', 'new one'],
		['start of abc', 'new one more'],
	],
	[
		'one that both typed at the end of, one after a new paragraph',
		['Budget 20'],
		['Budget 20 euro'],
		['Budget', 'new 20'],
		['Budget', 'new 20 euro'],
	],
	[
		'one word typed on, with a new paragraph in front of it',
		['Budget is 20'],
		['Budget is 200'],
		['Budget is', 'Totals 20'],
		['Budget is', 'Totals 200'],
	],
	[
		'one with a typed number, of which the one before was taken out',
		['1. a', '2. b'],
		['1. b'],
		['1. a', '2. b!'],
		['1. b!'],
	],
	['each takes out another', ['one', 'two'], ['one'], ['two'], ['']],
])('merges paragraphs: %s', (_name, base, local, room, expected) => {
	expect(rebased(base, local, room)).toStrictEqual(expected);
	expect(rebased(base, room, local)).toStrictEqual(expected);
});

const words = [
	'one',
	'two',
	'three',
	'new',
	'tea',
	'ten',
	'net',
	'eleven',
	'neon',
	'tree',
	'town',
	'wont',
	'note',
	'',
];

it.each([
	['a rebase', rebased, 20_000],
	['two writes at once', atOnce, 20_000],
] as const)('never tears a paragraph in %s', { timeout: 60_000 }, (_name, merge, cases) => {
	let state = 11;
	const below = (count: number): number => {
		state = (state * 1103515245 + 12345) & 0x7fffffff;
		return (state >> 8) % count;
	};
	const live = merge === atOnce;
	const wrong: unknown[] = [];
	for (let round = 0; round < cases; round++) {
		const left = [...words];
		// A paragraph like another could be either one: at once, which of them was meant is not known.
		const word = (empty = 0): string =>
			live ? left.splice(below(left.length - 1), 1)[0]! : words[below(words.length - 1 + empty)]!;
		const base = Array.from({ length: 2 + below(3) }, () => word(1));
		/** Edited paragraphs, by what they were. */
		const edited: [string, string][][] = [[], []];
		const gone = [new Set<number>(), new Set<number>()];
		const typedIn = [new Set<number>(), new Set<number>()];
		const [mine, theirs] = ['XY', 'PQ'].map((marks, who) => {
			const result: string[] = [];
			base.forEach((text, index) => {
				const last = index === base.length - 1;
				const kind = below(8);
				// At once, letters in a paragraph the other takes out have nowhere to go, nor has a
				// paragraph next to the last one when that goes; and one new in place of an old one is
				// typing in the old one: see docs/shared/collab.md.
				const spoken = live && (gone[0]!.has(index) || typedIn[0]!.has(index));
				const fresh = kind === 0 && !(live && gone[who]!.has(index - 1));
				if (fresh) {
					result.push(word());
				}
				if (kind === 1 && !(live && (last || typedIn[0]!.has(index)))) {
					gone[who]!.add(index);
				} else if (kind === 2 && text !== '' && !spoken) {
					// At once, typing at the very place of a new paragraph can end up on either side.
					const next = live
						? text.charAt(0) + marks + text.slice(1)
						: // As words of their own: of a word that both change only one version stays.
							who === 0
							? `${text} ${marks}`
							: `${marks} ${text}`;
					edited[who]!.push([text, next]);
					typedIn[who]!.add(index);
					result.push(next);
				} else {
					result.push(text);
				}
			});
			if (below(6) === 0) {
				result.push(word());
			}
			return result.length > 0 ? result : [base[0]!];
		}) as [string[], string[]];
		const allowed = new Set([...base, ...mine, ...theirs]);
		for (const [was, own] of edited[0]!) {
			for (const [old, other] of edited[1]!) {
				if (was === old) {
					allowed.add(other + own.slice(was.length));
				}
			}
		}
		const merged = merge(base, mine, theirs);
		const typed = [...edited[0]!, ...edited[1]!].map(([, now]) => (/XY|PQ/u.exec(now) ?? [''])[0]);
		const lost = typed.some((mark) => !merged.some((text) => text.includes(mark)));
		if (lost || merged.some((text) => !allowed.has(text) && merged.join('') !== '')) {
			wrong.push({ base, mine, theirs, merged });
		}
	}
	expect(wrong.slice(0, 5)).toStrictEqual([]);
	expect(wrong).toHaveLength(0);
});

it('keeps an edit in its paragraph among others much like it', { timeout: 60_000 }, () => {
	let state = 7;
	const below = (count: number): number => {
		state = (state * 1103515245 + 12345) & 0x7fffffff;
		return (state >> 8) % count;
	};
	const all = Array.from({ length: 81 }, (_, index) => {
		const [grew, quarter] = [1 + (index % 9), 1 + Math.floor(index / 9)];
		return `Revenue grew ${grew}% in Q${quarter}`;
	});
	const wrong: unknown[] = [];
	for (let round = 0; round < 20_000; round++) {
		const left = [...all];
		const take = (): string => left.splice(below(left.length), 1)[0]!;
		const base = Array.from({ length: 2 + below(4) }, take);
		// One takes paragraphs out and puts some in, the other types in one.
		const changed = base.flatMap((text) => {
			const kept = below(3) === 0 ? [] : [text];
			return below(4) === 0 ? [...kept, take()] : kept;
		});
		const at = below(base.length);
		const typed = base.map((text, index) => (index === at ? `${text}, typed` : text));
		if (!changed.includes(base[at]!)) {
			continue;
		}
		const expected = changed.map((text) => (text === base[at] ? typed[at]! : text));
		for (const [local, room] of [
			[changed, typed],
			[typed, changed],
		] as const) {
			const result = rebased(base, local, room);
			if (result.join('\n') !== expected.join('\n')) {
				wrong.push({ base, local, room, result });
			}
		}
	}
	expect(wrong.slice(0, 3)).toStrictEqual([]);
});
