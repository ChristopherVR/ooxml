// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import { history, undo } from 'prosemirror-history';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { editorBindings } from './editor-commands';
import { schema } from './schema';

let view: EditorView | undefined;
afterEach(() => view?.destroy());

function mount(sizes: readonly number[], from: number, to = from): EditorView {
	const runs = sizes.map((size, i) =>
		schema.text(i === 0 ? 'alpha' : ' beta', [
			schema.marks.font!.create({ family: 'Georgia', size, color: '#123456' }),
			...(i === 0 ? [schema.marks.bold!.create()] : []),
		]),
	);
	const doc = schema.node('doc', null, [schema.node('paragraph', { id: 'probe' }, runs)]);
	view = new EditorView(document.createElement('div'), {
		state: EditorState.create({
			doc,
			selection: TextSelection.create(doc, from, to),
			plugins: [history()],
		}),
	});
	return view;
}

function key(view: EditorView, chord: 'Ctrl-[' | 'Ctrl-]' | 'Mod-Shift-.'): void {
	editorBindings[chord]!(view.state, view.dispatch, view);
}

const font = (view: EditorView, pos: number) =>
	schema.marks.font!.isInSet(view.state.doc.nodeAt(pos)?.marks ?? [])?.attrs;

it('nudges mixed and half-point text independently and undoes the edit once', () => {
	const view = mount([10, 14.5], 1, 11);
	key(view, 'Ctrl-]');
	expect(font(view, 2)).toMatchObject({ size: 11, family: 'Georgia', color: '#123456' });
	expect(font(view, 8)?.size).toBe(15.5);
	expect(schema.marks.bold!.isInSet(view.state.doc.nodeAt(2)?.marks ?? [])).toBeDefined();
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(font(view, 2)?.size).toBe(10);
	expect(font(view, 8)?.size).toBe(14.5);
	key(view, 'Ctrl-[');
	expect(font(view, 2)?.size).toBe(9);
	expect(font(view, 8)?.size).toBe(13.5);
});

it('nudges only future typing at a caret, including repeated shortcuts', () => {
	const view = mount([12], 3);
	key(view, 'Ctrl-]');
	key(view, 'Ctrl-]');
	view.dispatch(view.state.tr.insertText('x'));
	expect(view.state.doc.textContent).toBe('alxpha');
	expect(font(view, 2)?.size).toBe(12);
	expect(font(view, 3)?.size).toBe(14);
	expect(font(view, 4)?.size).toBe(12);
});

it('keeps the existing preset ladder and blocks one-point changes while read-only', () => {
	const view = mount([12], 1, 6);
	key(view, 'Mod-Shift-.');
	expect(font(view, 2)?.size).toBe(14);
	view.setProps({ editable: () => false });
	key(view, 'Ctrl-[');
	expect(font(view, 2)?.size).toBe(14);
});
