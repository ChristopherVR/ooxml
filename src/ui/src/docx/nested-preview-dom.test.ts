import { describe, expect, it } from 'vitest';
import { schema } from './schema';

/** What the editor draws for the rows of a preview whose `rowsJson` a co-author sent. */
function drawnRows(rowsJson: string): unknown[] {
	const node = schema.nodes.nestedTablePreview!.create({ rowsJson });
	const [, , body] = node.type.spec.toDOM!(node) as unknown as [string, object, unknown[]];
	return body.slice(1);
}

describe('the preview of a nested table from a co-author', () => {
	it('draws the text of its cells', () => {
		expect(drawnRows(JSON.stringify([[{ text: 'a' }, { text: '<b>' }]]))).toEqual([
			['tr', ['td', 'a'], ['td', '<b>']],
		]);
	});

	it('never takes a cell for an element or for attributes', () => {
		const cells = [
			{ text: ['p', { title: 'x' }] },
			{ text: { title: 'x' } },
			{ text: 0 },
			null,
			{},
		];
		expect(drawnRows(JSON.stringify([cells]))).toEqual([['tr', ...cells.map(() => ['td', ''])]]);
	});

	it.each(['5', 'null', '{}', '"x"', '[null]', '[5]', 'no json'])(
		'draws an empty table for %s',
		(rowsJson) => {
			expect(drawnRows(rowsJson)).toEqual([]);
		},
	);
});
