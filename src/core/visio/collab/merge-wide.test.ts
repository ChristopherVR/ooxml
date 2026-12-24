// Edits of every kind to drawings that Visio saved, by two people, merged with random choices.
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { mergeDrawingSnapshots } from './merge-snapshots';
import { generator } from './test-support/random-edits';
import { faultsIn } from './test-support/sound';
import { statedBy, wideEdit } from './test-support/wide-edits';

const FILES = [
	'cross-functional-native',
	'dynamic-connector-native',
	'word-equation-native',
	'group-stencil-layer',
	'group-glued-connector',
	'validation-ignore-checked',
	'dynamic-connector-variants-native',
];
const SEEDS = Number(process.env.VISIO_MERGE_SEEDS ?? 14);
const FIRST = Number(process.env.VISIO_MERGE_FIRST ?? 1);

/** What `after` says otherwise than `before`; undefined for what it no longer has. */
function changes(before: Map<string, string>, after: Map<string, string>) {
	const keys = new Set([...before.keys(), ...after.keys()]);
	return [...keys].filter((key) => before.get(key) !== after.get(key));
}

async function edited(
	start: Uint8Array,
	name: string,
	count: number,
	next: (below: number) => number,
	fresh: () => string,
) {
	let bytes = start;
	const log: string[] = [];
	for (let i = 0; i < count * 6 && log.length < count; i++) {
		try {
			const edit = await wideEdit(bytes, `${name}${i}`, next, fresh);
			bytes = edit.bytes;
			log.push(edit.what);
		} catch {
			// The editor refuses the edit, or there is nothing it applies to.
		}
	}
	return { bytes, log };
}

describe('every kind of edit, merged with choices at random', () => {
	it.each(Array.from({ length: SEEDS }, (_, i) => FIRST + i))(
		'seed %i',
		async (seed) => {
			const next = generator(seed * 104_729);
			const file = FILES[seed % FILES.length]!;
			const native = new Uint8Array(
				readFileSync(new URL(`../__fixtures__/${file}.vsdx`, import.meta.url)),
			);
			let last = 1000;
			const start = await edited(native, 'b', 6, next, () => String(++last));
			const first = last;
			// Both give out the same numbers, as two editors would.
			const mine = await edited(start.bytes, 'm', 1 + next(8), next, () => String(++last));
			last = first;
			const theirs = await edited(start.bytes, 't', 1 + next(8), next, () => String(++last));
			const story = `${file} ${JSON.stringify({ base: start.log, mine: mine.log, theirs: theirs.log }, null, 1)}`;
			const files = [start.bytes, mine.bytes, theirs.bytes] as const;
			const faulty = new Set((await Promise.all(files.map(faultsIn))).flat());
			const isKnown = (page: string, shape?: string) => Number(shape ?? page) <= first;
			const [base, left, right] = (await Promise.all(
				files.map((bytes) => statedBy(bytes, isKnown)),
			)) as [Map<string, string>, Map<string, string>, Map<string, string>];
			const open = await mergeDrawingSnapshots(...files);
			const overlaps = open.status === 'unresolved' ? (open.overlaps ?? []) : [];
			if (open.status === 'unresolved')
				expect(overlaps.length, `${open.issues.join()} ${story}`).toBeGreaterThan(0);
			for (const side of ['mine', 'theirs', 'mixed'] as const) {
				const choices = Object.fromEntries(
					overlaps.map(({ id }) => [id, side === 'mixed' ? (next(2) ? 'mine' : 'theirs') : side]),
				);
				const result = await mergeDrawingSnapshots(...files, { choices });
				const at = `${side} ${story} ${JSON.stringify(overlaps.map((o) => o.where))}`;
				if (result.status !== 'merged') throw new Error(`${result.issues.join()} ${at}`);
				expect(
					(await faultsIn(result.bytes)).filter((fault) => !faulty.has(fault)),
					at,
				).toEqual([]);
				const stated = await statedBy(result.bytes, isKnown);
				if (side !== 'mixed') {
					const own = side === 'mine' ? left : right;
					const wanted = changes(base, own);
					expect(
						wanted.map((key) => [key, stated.get(key)]),
						at,
					).toEqual(wanted.map((key) => [key, own.get(key)]));
				}
				for (const [key, value] of stated)
					expect([left.get(key), right.get(key)], `${key} ${at}`).toContain(value);
			}
		},
		120_000,
	);
});
