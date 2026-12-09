import { findDocxText } from '../../../automation/docx-find';
import { createDocument } from '../../../docx/model';
import { saveDocx } from '../../../docx/save';
import type { SecurityCase } from '../case';

async function refusal(work: Promise<unknown>): Promise<string> {
	try {
		await work;
		return 'accepted';
	} catch (error) {
		return (error as Error).message.split(':')[0] ?? '';
	}
}

export const cases: readonly SecurityCase[] = [
	{
		// Sixty paragraphs of 10,000 characters: the worst pattern the guard accepts is quadratic in
		// each (a fraction of a second), so a search without its time budget blocks for many seconds.
		name: 'a regular expression find stops within its time budget, however many paragraphs',
		limits: { ms: 8000, heapMb: 256 },
		async run() {
			const model = createDocument();
			model.blocks = Array.from({ length: 60 }, (_, index) => ({
				type: 'paragraph' as const,
				id: `p${index}`,
				runs: [{ text: `${'a'.repeat(10_000)};` }],
			}));
			const bytes = await saveDocx(model);
			const found = await findDocxText(bytes, '\\w{1,10}\\w+;', { regex: true });
			return {
				nested: await refusal(findDocxText(bytes, '(a+)+$', { regex: true })),
				stopped: found.unsearched > 0,
			};
		},
		expected: { nested: 'The regular expression is refused', stopped: true },
	},
];
