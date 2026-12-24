// Random edits by two people to one drawing, merged with choices taken at random. Whatever is
// chosen, the file is whole, nothing that one person changed alone is lost when their side is
// taken, and no value comes from nowhere.
import { describe, expect, it } from 'vitest';
import type { MergeOverlap } from '../../text/merge-overlap';
import { createVsdx } from '../index';
import { mergeDrawingSnapshots } from './merge-snapshots';
import { type Facts, type Shape, facts, generator, randomEdit } from './test-support/random-edits';
import { faultsIn } from './test-support/sound';

const PROPERTIES = [
	'page',
	'groups',
	'pin',
	'width',
	'text',
	'master',
	'picture',
	'glued',
] as const;
/** A connector is laid out again when its shapes moved, so its own place is not compared. */
const pick = (shape: Shape | undefined): Record<string, string> | undefined =>
	shape &&
	Object.fromEntries(
		PROPERTIES.filter((name) => !shape.line || (name !== 'pin' && name !== 'width')).map((name) => [
			name,
			[shape[name]].flat().sort().join(),
		]),
	);

/** What `after` holds that differs from `before`, by shape and property; `gone` for a shape. */
function changes(before: Facts, after: Facts): Map<string, string> {
	const out = new Map<string, string>();
	for (const name of new Set([...before.shapes.keys(), ...after.shapes.keys()])) {
		const [a, b] = [pick(before.shapes.get(name)), pick(after.shapes.get(name))];
		if (a && !b) out.set(`${name} gone`, 'yes');
		else if (b)
			for (const [property, value] of Object.entries(b))
				if (a?.[property] !== value) out.set(`${name} ${property}`, value);
	}
	return out;
}

async function edited(
	start: Uint8Array,
	names: string,
	count: number,
	next: (below: number) => number,
	connectors: boolean,
): Promise<{ bytes: Uint8Array; log: string[] }> {
	let bytes = start;
	const log: string[] = [];
	for (let i = 0; i < count * 3 && log.length < count; i++) {
		const edit = randomEdit(await facts(bytes), `${names}${i}`, next, connectors);
		if (!edit) continue;
		try {
			bytes = await edit.change(bytes);
			log.push(edit.what);
		} catch {
			// An edit that the editor refuses is none.
		}
	}
	return { bytes, log };
}

const ORPHAN = 'nothing refers to visio/media/';
const SEEDS = Number(process.env.VISIO_MERGE_SEEDS ?? 24);
const FIRST = Number(process.env.VISIO_MERGE_FIRST ?? 1);

describe('choices for saved drawings, at random', () => {
	it.each(Array.from({ length: SEEDS }, (_, i) => FIRST + i))(
		'seed %i',
		async (seed) => {
			const next = generator(seed * 7919);
			const connectors = seed % 2 === 0;
			const start = await edited(await createVsdx(), 'b', 8, next, connectors);
			const mine = await edited(start.bytes, 'm', 1 + next(6), next, connectors);
			const theirs = await edited(start.bytes, 't', 1 + next(6), next, connectors);
			const story = JSON.stringify(
				{ base: start.log, mine: mine.log, theirs: theirs.log },
				null,
				1,
			);
			const files = [start.bytes, mine.bytes, theirs.bytes] as const;
			const known = new Set((await Promise.all(files.map(faultsIn))).flat());
			// The editor leaves the pictures of a deleted page behind, under a name that can change.
			const isKnown = (fault: string) =>
				known.has(fault) ||
				(fault.startsWith(ORPHAN) && [...known].some((f) => f.startsWith(ORPHAN)));
			const [base, left, right] = await Promise.all(files.map(facts));
			const merge = async (side: (overlap: MergeOverlap) => 'mine' | 'theirs') => {
				const first = await mergeDrawingSnapshots(...files);
				if (first.status === 'merged') return first.bytes;
				expect(first.overlaps?.length, `${first.issues.join()} ${story}`).toBeGreaterThan(0);
				const overlaps = first.overlaps!;
				expect(new Set(overlaps.map(({ id }) => id)).size).toBe(overlaps.length);
				for (const { mine: a, theirs: b, place } of overlaps) {
					expect(place.length).toBeGreaterThan(0);
					expect(a ?? b, story).toBeDefined();
				}
				const choices = Object.fromEntries(overlaps.map((o) => [o.id, side(o)]));
				const result = await mergeDrawingSnapshots(...files, { choices });
				if (result.status !== 'merged') throw new Error(`${result.issues.join()} ${story}`);
				return result.bytes;
			};
			const own = [changes(base!, left!), changes(base!, right!)] as const;
			for (const [name, side] of [
				['mine', () => 'mine'],
				['theirs', () => 'theirs'],
				['mixed', () => (next(2) ? 'mine' : 'theirs')],
			] as const) {
				const bytes = await merge(side as () => 'mine' | 'theirs');
				const at = `${name} ${story}`;
				expect(
					(await faultsIn(bytes)).filter((fault) => !isKnown(fault)),
					at,
				).toEqual([]);
				const result = await facts(bytes);
				expect(result.faults, at).toEqual([]);
				if (name !== 'mixed') {
					const got = changes(base!, result);
					const wanted = own[name === 'mine' ? 0 : 1];
					expect(
						Object.fromEntries([...wanted.keys()].map((key) => [key, got.get(key)])),
						at,
					).toEqual(Object.fromEntries(wanted));
				}
				for (const shape of result.shapes.values()) {
					const sides = [left!, right!].map((f) => pick(f.shapes.get(shape.name)));
					expect(sides.some(Boolean), `${shape.name} ${at}`).toBe(true);
					for (const [property, value] of Object.entries(pick(shape)!)) {
						// A shape that one of them deleted takes its connectors' glue with it.
						// A page whose number was freed and given out again counts as renamed.
						if (property === 'glued' || property === 'page') continue;
						expect(
							sides.map((s) => s?.[property]),
							`${shape.name} ${property} ${at}`,
						).toContain(value);
					}
				}
			}
		},
		120_000,
	);
});
