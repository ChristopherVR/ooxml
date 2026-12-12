import { insertDocxField } from '../../../automation/docx-fields';
import { findDocxText, listDocxFields } from '../../../automation/docx-find';
import { createDocument } from '../../../docx/model';
import { saveDocx } from '../../../docx/save';
import {
	nestedSpanningFieldsBody,
	spanningFieldDocx,
} from '../../../docx/test-support/spanning-field-fixture';
import { repeatedGroups } from '../../regex-guard-patterns.json';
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
		// Word 16 reads each of these as a field that loads a file or a network path on update.
		name: 'an inserted field never names a source outside the document, however it is spelled',
		limits: { ms: 2000, heapMb: 64 },
		async run() {
			const model = createDocument();
			model.blocks = [{ type: 'paragraph', id: 'p0', runs: [{ text: 'See ' }] }];
			const bytes = await saveDocx(model);
			const spellings = [
				'"INCLUDETEXT" "\\\\host.test\\share\\a.docx"',
				'\\INCLUDETEXT "\\\\host.test\\share\\a.docx"',
				'"INCLUDE"TEXT "\\\\host.test\\share\\a.docx"',
				'IMPORT "\\\\host.test\\share\\a.png"',
			];
			return Promise.all(
				spellings.map((instruction) =>
					refusal(
						insertDocxField(bytes, { paragraphId: 'p0', runIndex: 0, offset: 4, instruction }),
					),
				),
			);
		},
		expected: Array(4).fill(
			'A field whose result comes from outside the document (a file, a link, another program, the user or the machine) is refused',
		),
	},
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
				nested: await refusal(findDocxText(bytes, repeatedGroups[0]!, { regex: true })),
				stopped: found.unsearched > 0,
			};
		},
		expected: { nested: 'The regular expression is refused', stopped: true },
	},
	{
		// Two thousand fields nested in each other's result, all ending in the last paragraph: finding
		// each `end` by rescanning the paragraphs after its `begin`, and reading each field's whole
		// range, is cubic in the fields, so listing them blocks for many seconds.
		name: 'listing fields nested across paragraphs stays linear, each result bounded',
		limits: { ms: 4000, heapMb: 64 },
		async run() {
			const bytes = await spanningFieldDocx(nestedSpanningFieldsBody(2000));
			const { fields, total } = await listDocxFields(bytes, { maxResults: 10 });
			return { total, first: fields[0]?.result.length };
		},
		expected: { total: 2000, first: 10_000 },
	},
];
