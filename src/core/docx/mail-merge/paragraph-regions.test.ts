import { describe, expect, it } from 'vitest';
import { documentParagraphs } from '../cell-blocks';
import type { Block } from '../model';
import { loadDocx } from '../parse';
import { mergeFields } from './index';
import { paragraph, run, simple, template } from './test-fixture';

const text = (blocks: readonly Block[]) =>
	documentParagraphs(blocks).map((item) => item.runs.map((run) => run.text).join(''));

describe('paragraph regions', () => {
	it.each([
		{ rows: [], expected: ['Dear Global,  from Global'] },
		{ rows: [{ value: '1' }], expected: ['Dear Global, A1', 'B1 from Global'] },
		{
			rows: [{ value: '1' }, { value: '2' }, { value: '3' }],
			expected: ['Dear Global, A1', 'B1A2', 'B2A3', 'B3 from Global'],
		},
	])(
		'repeats only the content inside paragraph markers ($rows.length records)',
		async ({ rows, expected }) => {
			const name = simple('MERGEFIELD name');
			const value = simple('MERGEFIELD value');
			const loaded = await template(
				paragraph(
					run('Dear ') +
						name +
						run(', ') +
						simple('MERGEFIELD TableStart:Items') +
						run('A') +
						value,
				) +
					paragraph(run('B') + value + simple('MERGEFIELD TableEnd:Items') + run(' from ') + name),
			);
			const merged = await mergeFields(
				loaded.model,
				{
					values: { name: 'Global' },
					regions: { Items: rows.map((row) => ({ ...row, name: 'Row' })) },
				},
				{ unlink: true },
			);
			const reopened = await loadDocx(await loaded.save(merged.model));
			expect(text(reopened.model.blocks)).toEqual(expected);
			expect(
				merged.results.filter((result) => result.name === 'name').map((result) => result.region),
			).toEqual([undefined, undefined]);
		},
	);

	it('keeps outside text on the first and last copy of a single-paragraph region', async () => {
		const loaded = await template(
			paragraph(
				run('Before ') +
					simple('MERGEFIELD TableStart:Items') +
					simple('MERGEFIELD value') +
					simple('MERGEFIELD TableEnd:Items') +
					run(' After'),
			),
		);
		const merged = await mergeFields(
			loaded.model,
			{ values: {}, regions: { Items: [{ value: 'one' }, { value: 'two' }] } },
			{ unlink: true },
		);
		const reopened = await loadDocx(await loaded.save(merged.model));
		expect(text(reopened.model.blocks)).toEqual(['Before one', 'two After']);
	});
});
