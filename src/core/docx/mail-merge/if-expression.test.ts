import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { listMergeFields, loadDocx, mergeFields, refreshComputedFields } from '../index';
import type { Block } from '../model';

const fixture = async (name: string) =>
	new Uint8Array(await readFile(new URL(`./__fixtures__/${name}.docx`, import.meta.url)));
const texts = (blocks: readonly Block[]) =>
	blocks.map((block) =>
		block.type === 'paragraph' ? block.runs.map((run) => run.text).join('') : '',
	);

// `IF expression "yes" "no"` without an operator, as Word 16 updates it (#689).
describe('IF fields without a relational operator (#689)', () => {
	it('evaluates the expression from the document as Word shows it', async () => {
		const loaded = await loadDocx(await fixture('if-no-operator'));
		expect(texts(refreshComputedFields(loaded.model, { body: true }).blocks)).toEqual([
			'A: yes',
			'B: no',
		]);
	});

	it('leaves an IF holding a nested field to the merge', async () => {
		const loaded = await loadDocx(await fixture('if-no-operator-mergefield'));
		expect(texts(refreshComputedFields(loaded.model, { body: true }).blocks)).toEqual(['C: ?']);
	});

	it.each([
		{ line2: 'x', expected: 'C: yes' },
		{ line2: ' ', expected: 'C: yes' },
		{ line2: '', expected: 'C: no' },
	])(
		'fills the MERGEFIELD expression first, line2="$line2", unlinked or not',
		async ({ line2, expected }) => {
			for (const unlink of [true, false]) {
				const loaded = await loadDocx(await fixture('if-no-operator-mergefield'));
				const { model, results } = await mergeFields(
					loaded.model,
					{ values: { line2 } },
					{ unlink },
				);
				expect(results).toEqual([{ name: 'line2', story: 'body', status: 'filled' }]);
				const reopened = await loadDocx(await loaded.save(model));
				expect(texts(reopened.model.blocks)).toEqual([expected]);
				if (unlink) expect((await listMergeFields(reopened.model)).fields).toEqual([]);
			}
		},
	);

	it('keeps the saved result where Word reports an unknown op code', async () => {
		const loaded = await loadDocx(await fixture('if-no-operator-mergefield'));
		const { model, results } = await mergeFields(
			loaded.model,
			{ values: { line2: '0.00' } },
			{ unlink: true },
		);
		expect(results.map(({ name, status }) => [name, status])).toEqual([
			['line2', 'filled'],
			['IF', 'invalid'],
		]);
		expect(texts(model.blocks)).toEqual(texts(loaded.model.blocks));
	});
});
