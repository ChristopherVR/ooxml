import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { changedRanges } from './changed-ranges';

const schema = new Schema({
	nodes: { doc: { content: 'paragraph+' }, paragraph: { content: 'text*' }, text: {} },
});

describe('changedRanges', () => {
	it('maps every step once through the steps after it', () => {
		const doc = schema.node('doc', null, [schema.node('paragraph', null, schema.text('abcdef'))]);
		const tr = EditorState.create({ doc }).tr;
		tr.insertText('XY', 2); // aXYbcdef: [2, 4]
		tr.delete(1, 2); // XYbcdef: the insertion moves to [1, 3], the deletion is [1, 1]
		tr.insertText('Z', 8); // XYbcdefZ: [8, 9]
		expect(changedRanges(tr.mapping.maps)).toEqual([
			{ from: 1, to: 3 },
			{ from: 1, to: 1 },
			{ from: 8, to: 9 },
		]);
	});

	it('maps positions a step changed without a map', () => {
		const doc = schema.node('doc', null, [schema.node('paragraph', null, schema.text('abc'))]);
		const tr = EditorState.create({ doc }).tr.insertText('X', 1).insertText('Y', 1);
		expect(changedRanges(tr.mapping.maps, [{ step: 0, from: 3, to: 4 }])).toContainEqual({
			from: 4,
			to: 5,
		});
	});
});
