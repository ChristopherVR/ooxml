// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { Schema, type Node } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { Decoration, DecorationSet, EditorView } from 'prosemirror-view';
import { createDecorationSet, removeDecorations, withChildLookup } from './decoration-tree';

const schema = new Schema({
	nodes: {
		doc: { content: 'block+' },
		paragraph: { group: 'block', content: 'inline*', toDOM: () => ['p', 0] },
		box: { group: 'block', content: 'block+', toDOM: () => ['section', 0] },
		rule: { group: 'block', toDOM: () => ['hr'] },
		text: { group: 'inline' },
	},
});

/** `DecorationSet.eq`, which the view uses to compare sets (internal in the typings). */
const same = (a: unknown, b: unknown) => (a as { eq(other: unknown): boolean }).eq(b);

const p = (text: string) => schema.node('paragraph', null, text ? [schema.text(text)] : []);
const doc = schema.node('doc', null, [
	p('first'),
	schema.node('box', null, [p('inside one'), p('inside two')]),
	schema.node('rule'),
	p(''),
	p('last paragraph'),
]);

/** A mix of every kind of decoration, at the top level and nested. */
function decorations(target: Node): Decoration[] {
	const result: Decoration[] = [];
	target.descendants((node, pos) => {
		if (node.isBlock) result.push(Decoration.node(pos, pos + node.nodeSize, { class: `n${pos}` }));
		if (node.isText) {
			result.push(Decoration.inline(pos, pos + node.nodeSize, { class: `i${pos}` }));
			result.push(
				Decoration.widget(pos + 1, () => document.createElement('b'), { key: `w${pos}` }),
			);
		}
	});
	result.push(Decoration.widget(0, () => document.createElement('i'), { key: 'start' }));
	result.push(
		Decoration.widget(target.content.size, () => document.createElement('i'), { key: 'end' }),
	);
	return result;
}

describe('createDecorationSet', () => {
	it('builds the tree DecorationSet.create builds', () => {
		const built = createDecorationSet(doc, decorations(doc));
		expect(same(built, DecorationSet.create(doc, decorations(doc)))).toBe(true);
		expect(built.find()).toHaveLength(decorations(doc).length);
	});

	it('keeps an inline decoration that spans top-level nodes on the top level', () => {
		const spanning = [Decoration.inline(2, 20, { class: 'wide' }), ...decorations(doc)];
		const built = createDecorationSet(doc, spanning.slice());
		expect(same(built, DecorationSet.create(doc, spanning.slice()))).toBe(true);
	});

	it('leaves decorations create would drop to create', () => {
		const stray = [Decoration.node(1, 4, { class: 'stray' }), Decoration.inline(3, 3, {})];
		const built = createDecorationSet(doc, [...stray, ...decorations(doc)]);
		expect(same(built, DecorationSet.create(doc, [...stray, ...decorations(doc)]))).toBe(true);
		expect(built.find().length).toBe(decorations(doc).length);
	});

	it('returns the empty set for no decorations', () => {
		expect(createDecorationSet(doc, [])).toBe(DecorationSet.empty);
	});
});

describe('withChildLookup', () => {
	const nodeOnly = (target: Node) => {
		const result: Decoration[] = [];
		target.descendants((node, pos) => {
			if (node.isBlock)
				result.push(Decoration.node(pos, pos + node.nodeSize, { class: `n${pos}` }));
		});
		return result;
	};

	it('gives every child what the plain set gives it', () => {
		const plain = DecorationSet.create(doc, nodeOnly(doc));
		const lookup = withChildLookup(plain);
		expect(lookup).not.toBe(plain);
		doc.forEach((child, offset) =>
			expect(same(lookup.forChild(offset, child), plain.forChild(offset, child))).toBe(true),
		);
		expect(lookup.find()).toEqual(plain.find());
	});

	it('leaves a set with inline decorations on the top level as it is', () => {
		const plain = DecorationSet.create(doc, [Decoration.inline(2, 20, { class: 'wide' })]);
		expect(withChildLookup(plain)).toBe(plain);
	});

	it('draws a view exactly as the plain set does, before and after an edit', () => {
		const render = (wrap: (set: DecorationSet) => DecorationSet) => {
			const view = new EditorView(document.createElement('div'), {
				state: EditorState.create({ doc }),
				decorations: (state) => wrap(DecorationSet.create(state.doc, nodeOnly(state.doc))),
			});
			const before = view.dom.innerHTML;
			view.dispatch(view.state.tr.insertText('typed ', 1).insertText('more', 20));
			const after = view.dom.innerHTML;
			view.destroy();
			return [before, after];
		};
		expect(render(withChildLookup)).toEqual(render((set) => set));
	});
});

describe('removeDecorations', () => {
	it('removes what set.remove removes, at the top level, nested and through a child lookup', () => {
		const set = createDecorationSet(doc, decorations(doc));
		const found = set.find();
		for (const pick of [
			(decoration: Decoration) => decoration.from === 0,
			(decoration: Decoration) => decoration.from > 7 && decoration.to < 30,
			(decoration: Decoration) => decoration.from % 3 === 0,
			() => true,
		]) {
			const stale = found.filter(pick);
			const expected = set.remove(stale.slice());
			expect(same(removeDecorations(set, stale), expected)).toBe(true);
			expect(same(removeDecorations(withChildLookup(set), stale), expected)).toBe(true);
		}
		expect(removeDecorations(set, [])).toBe(set);
	});
});
