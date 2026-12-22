import { loadDocx } from '../../../docx/parse';
import type { Paragraph } from '../../../docx/model';
import { docx } from '../../../docx/test-support/compare-docs';
import type { SecurityCase } from '../case';

// The date of a tracked change that is a long run of `T`: the pattern that adds a missing colon to
// its offset started a scan at each of them, so its time grew with the square of the length.
export const cases: readonly SecurityCase[] = [
	{
		name: 'the date of a tracked change is read in time that follows its length',
		limits: { ms: 2_000, heapMb: 128 },
		async run() {
			const date = 'T'.repeat(400_000);
			const { model } = await loadDocx(
				await docx(
					`<w:p><w:ins w:id="1" w:author="a" w:date="${date}"><w:r><w:t>x</w:t></w:r></w:ins></w:p>`,
				),
			);
			const [run] = (model.blocks[0] as Paragraph).runs;
			return { text: run?.text, kept: run?.revision?.date === date };
		},
		expected: { text: 'x', kept: true },
	},
];
