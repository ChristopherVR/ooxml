import { Schema } from 'prosemirror-model';
import { describe, expect, it } from 'vitest';
import type { PlacedAnchor } from './anchor-mapping';
import { wholeComments } from './comment-lifecycle';
import { copiedRanges } from './cut-anchors';
import { markSpecs } from './schema-marks';

const schema = new Schema({
	nodes: { doc: { content: 'paragraph+' }, paragraph: { content: 'text*' }, text: {} },
	marks: markSpecs,
});
const commented = (text: string, ...ids: string[]) =>
	schema.text(text, [schema.mark('comment', { ids })]);
// "abc" is at 1 to 4, "def" at 6 to 9.
const doc = schema.node('doc', null, [
	schema.node('paragraph', null, [schema.text('a'), commented('bc', '0')]),
	schema.node('paragraph', null, [commented('d', '0', '1'), schema.text('ef')]),
]);

describe('what is copied whole', () => {
	const edge = (name: string, side: 'start' | 'end', pos: number) =>
		({ name, edge: side, pos }) as PlacedAnchor;
	const anchors = [
		edge('Across', 'start', 2),
		edge('Across', 'end', 8),
		edge('Inside', 'start', 6),
		edge('Inside', 'end', 7),
	];

	it('is a range with both its edges, by its place in the text', () => {
		expect(copiedRanges(doc, 1, 9, anchors)).toMatchObject({
			size: 8,
			inText: true,
			anchors: [{ pos: 1 }, { pos: 7 }, { pos: 5 }, { pos: 6 }],
		});
		expect(copiedRanges(doc, 6, 9, anchors)!.anchors.map(({ name }) => name)).toEqual([
			'Inside',
			'Inside',
		]);
		expect(copiedRanges(doc, 1, 4, anchors)).toBeNull();
	});

	it('is a comment with all the text it is on', () => {
		expect([...wholeComments(doc, 1, 9)]).toEqual(['0', '1']);
		expect([...wholeComments(doc, 6, 9)]).toEqual(['1']);
		expect([...wholeComments(doc, 3, 9)]).toEqual(['1']);
	});
});
