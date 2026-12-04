import { Fragment, Schema, Slice, type Node } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import { subtreeSome } from './subtree-some';

const schema = new Schema({
	nodes: {
		doc: { content: 'block+' },
		text: { group: 'inline' },
		marker: { group: 'inline', inline: true, atom: true },
		paragraph: { group: 'block', content: 'inline*' },
		quote: { group: 'block', content: 'paragraph+' },
	},
});
const paragraph = (...content: Node[]) => schema.node('paragraph', null, content);
const text = (value: string) => schema.text(value);

describe('subtreeSome', () => {
	it('finds a node at any depth, the leaves included', () => {
		const hasMarker = subtreeSome((node) => node.type.name === 'marker');
		const plain = schema.node('doc', null, [paragraph(text('a')), paragraph(text('b'))]);
		const nested = schema.node('doc', null, [
			paragraph(text('a')),
			schema.node('quote', null, [paragraph(text('b'), schema.node('marker'))]),
		]);
		expect(hasMarker(plain)).toBe(false);
		expect(hasMarker(nested)).toBe(true);
		expect(hasMarker(nested.child(0))).toBe(false);
		expect(hasMarker(nested.child(1))).toBe(true);
		expect(hasMarker(schema.node('marker'))).toBe(true);
	});

	it('tests only the blocks an edit replaced once the document before it was checked', () => {
		const tested: Node[] = [];
		const hasMarker = subtreeSome((node) => {
			tested.push(node);
			return node.type.name === 'marker';
		});
		const blocks = Array.from({ length: 50 }, (_, index) => paragraph(text(`paragraph ${index}`)));
		const state = EditorState.create({ doc: schema.node('doc', null, blocks) });
		expect(hasMarker(state.doc)).toBe(false);
		const split = state.apply(state.tr.split(5)).doc;
		tested.length = 0;
		expect(hasMarker(split)).toBe(false);
		// The new document, the two halves of the split paragraph and their text.
		expect(tested.filter((node) => node.type.name === 'paragraph')).toHaveLength(2);
		expect(tested.filter((node) => node.isText)).toHaveLength(2);
		const marked = split.replace(4, 4, new Slice(Fragment.from(schema.node('marker')), 0, 0));
		expect(hasMarker(marked)).toBe(true);
	});
});
