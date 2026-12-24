// Every kind of content that both versions of a workbook changed can be settled by a choice. The
// result is the chosen version with what only the other one changed, and nothing else.
import { describe, expect, it } from 'vitest';
import type { MergeSide } from '../../text/merge-overlap';
import { caseFiles, differences, MERGE_CASES } from './merge-cases-fixtures';
import { mergeWorkbookSnapshots } from './merge-snapshots';

describe('a choice for every kind of overlap', () => {
	it.each(MERGE_CASES.map((item) => [item.name, item] as const))('%s', async (_name, item) => {
		const { base, mine, theirs, expected } = await caseFiles(item);
		const result = await mergeWorkbookSnapshots(base, mine, theirs);
		const overlaps = result.status === 'unresolved' ? (result.overlaps ?? []) : [];
		expect(
			overlaps.map(({ place }) => place.at(-1)!.kind),
			JSON.stringify(result.status === 'merged' ? 'merged' : result),
		).toEqual(item.kinds);
		for (const side of ['mine', 'theirs'] satisfies MergeSide[]) {
			const chosen = await mergeWorkbookSnapshots(base, mine, theirs, {
				choices: Object.fromEntries(overlaps.map(({ id }) => [id, side])),
			});
			if (chosen.status !== 'merged') throw new Error(JSON.stringify(chosen));
			expect(await differences(chosen.bytes, expected[side]), side).toEqual([]);
		}
	});
});
