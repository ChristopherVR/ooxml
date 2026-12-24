import { describe, expect, it } from 'vitest';
import type { MergeOverlap } from '../../text/merge-overlap';
import { caseFiles, MERGE_CASES } from './merge-cases-fixtures';
import { WORKBOOK_PLACE_NAMES } from './merge-place-names';
import { mergeWorkbookSnapshots } from './merge-snapshots';

/** Steps whose name is always one of ours; the others can have a name of the document. */
const isOwn = ({ kind, name }: MergeOverlap['place'][number]) => name && kind === 'settings';

describe('the names in the places of a workbook merge', () => {
	it('are in the list that a dialog translates', async () => {
		const known = new Set<string>(WORKBOOK_PLACE_NAMES);
		const used = new Set<string>();
		for (const item of MERGE_CASES) {
			const { base, mine, theirs } = await caseFiles(item);
			const result = await mergeWorkbookSnapshots(base, mine, theirs);
			if (result.status === 'merged') throw new Error(item.name);
			for (const step of (result.overlaps ?? []).flatMap(({ place }) => place)) {
				if (isOwn(step)) expect(known, item.name).toContain(step.name);
				if (step.name && known.has(step.name)) used.add(step.name);
			}
		}
		expect([...used].sort()).toEqual(
			expect.arrayContaining(['link', 'name', 'page setup', 'protection', 'sheet order', 'title']),
		);
	});

	it('are listed once', () => {
		expect(new Set(WORKBOOK_PLACE_NAMES).size).toBe(WORKBOOK_PLACE_NAMES.length);
	});
});
