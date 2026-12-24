import { describe, expect, it } from 'vitest';
import { MERGE_CASES, filesOf } from '../test-support/merge-cases';
import { auditPackage, EditedFile } from '../test-support/merge-files';
import type { MergeSide } from '../text/merge-overlap';
import { mergePptxSnapshots } from '../pptx/merge-snapshots';
import { mergeDocxSnapshots } from './merge-snapshots';

describe.each(MERGE_CASES)('$name', (entry) => {
	const merge = entry.type === 'pptx' ? mergePptxSnapshots : mergeDocxSnapshots;

	it('asks at the place itself, and both answers lead to a valid file', async () => {
		const files = await filesOf(entry);
		const known = new Set((await Promise.all(files.map(auditPackage))).flat());
		const first = await merge(...files);
		const overlaps = first.status === 'unresolved' ? first.overlaps : [];
		expect(
			overlaps?.map(({ where }) => where),
			first.status === 'unresolved' ? first.issues.join('\n') : '',
		).toEqual(entry.where);
		for (const side of ['mine', 'theirs'] as const) {
			const choices: Record<string, MergeSide> = {};
			let result = first;
			for (let round = 0; round < 4 && result.status === 'unresolved'; round++) {
				for (const { id } of result.overlaps!) choices[id] = side;
				result = await merge(...files, { choices });
			}
			if (result.status !== 'merged') throw new Error(result.issues.join('\n'));
			expect((await auditPackage(result.bytes)).filter((fault) => !known.has(fault))).toEqual([]);
			await EditedFile.open(result.bytes);
		}
	});
});
