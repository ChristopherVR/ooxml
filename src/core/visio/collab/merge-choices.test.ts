// Each kind of overlap between two saved versions of a drawing, with either version chosen.
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { mergeDrawingSnapshots } from './merge-snapshots';
import { MERGE_CASES, versionsOf } from './test-support/merge-cases';
import { faultsIn } from './test-support/sound';
import { statedBy } from './test-support/wide-edits';

const FOLDER = process.env.VISIO_MERGE_CASES;

describe('choices between two saved versions of a drawing', () => {
	it.each(MERGE_CASES.map((item) => [item.name, item] as const))('%s', async (name, item) => {
		const files = await versionsOf(item);
		const write = (kind: string, bytes: Uint8Array) => {
			if (!FOLDER) return;
			mkdirSync(join(FOLDER, name), { recursive: true });
			writeFileSync(join(FOLDER, name, `${kind}.vsdx`), bytes);
		};
		for (const [i, kind] of ['base', 'mine', 'theirs'].entries()) write(kind, files[i]!);
		const open = await mergeDrawingSnapshots(...files);
		if (!item.places.length) {
			if (open.status !== 'merged') throw new Error(open.issues.join());
			expect(await faultsIn(open.bytes)).toEqual([]);
			write('merged', open.bytes);
			return;
		}
		if (open.status === 'merged') throw new Error('Merged without asking.');
		const overlaps = open.overlaps ?? [];
		expect(overlaps.map(({ place }) => place.map(({ kind }) => kind).join(' ')).sort()).toEqual(
			[...item.places].sort(),
		);
		// Nothing is applied for a choice that belongs to something else.
		expect((await mergeDrawingSnapshots(...files, { choices: { other: 'mine' } })).status).toBe(
			'unresolved',
		);
		const isKnown = (_page: string, shape?: string) => Number(shape ?? 0) < 20;
		const [base, ...sides] = await Promise.all(files.map((bytes) => statedBy(bytes, isKnown)));
		for (const [i, side] of (['mine', 'theirs'] as const).entries()) {
			for (const { mine, theirs } of overlaps) expect(mine ?? theirs).toBeDefined();
			const result = await mergeDrawingSnapshots(...files, {
				choices: Object.fromEntries(overlaps.map(({ id }) => [id, side])),
			});
			if (result.status !== 'merged') throw new Error(result.issues.join());
			write(`merged-${side}`, result.bytes);
			expect(await faultsIn(result.bytes)).toEqual([]);
			const stated = await statedBy(result.bytes, isKnown);
			const own = sides[i]!;
			const changed = [...new Set([...base!.keys(), ...own.keys()])].filter(
				(key) => base!.get(key) !== own.get(key),
			);
			expect(changed.map((key) => [key, stated.get(key)])).toEqual(
				changed.map((key) => [key, own.get(key)]),
			);
		}
	});
});
