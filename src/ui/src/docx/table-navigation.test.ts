// @vitest-environment jsdom
import { expect, it } from 'vitest';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { schema } from './schema';
import { cellTab, cellVertical } from './table-navigation';

const cell = (id: string, text: string) =>
	schema.nodes.tableCell!.create(null, schema.nodes.paragraph!.create({ id }, schema.text(text)));

function setup() {
	const table = schema.nodes.table!.create({ id: 't' }, [
		schema.nodes.tableRow!.create(null, [cell('a', 'A1'), cell('b', 'B1')]),
		schema.nodes.tableRow!.create(null, [cell('c', 'A2'), cell('d', 'B2')]),
	]);
	const doc = schema.nodes.doc!.create(null, [table, schema.nodes.paragraph!.create({ id: 'z' })]);
	const view = new EditorView(document.createElement('div'), {
		state: EditorState.create({ doc, schema }),
	});
	return view;
}
const cellText = (view: EditorView) =>
	view.state.doc.textBetween(view.state.selection.from, view.state.selection.to);

it('moves through cells in reading order and selects their text', () => {
	const view = setup();
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 3)));
	expect(cellText(view)).toBe('');
	cellTab(1)(view.state, view.dispatch, view);
	expect(cellText(view)).toBe('B1');
	cellTab(1)(view.state, view.dispatch, view);
	expect(cellText(view)).toBe('A2');
	cellTab(-1)(view.state, view.dispatch, view);
	expect(cellText(view)).toBe('B1');
	view.destroy();
});

it('adds a row when Tab leaves the last cell and ignores text outside tables', () => {
	const view = setup();
	let pos = 0;
	view.state.doc.descendants((node, at) => {
		if (node.isText && node.text === 'B2') pos = at + 1;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, pos)));
	expect(cellTab(1)(view.state, view.dispatch, view)).toBe(true);
	expect(view.state.doc.child(0).childCount).toBe(3);
	view.dispatch(view.state.tr.setSelection(TextSelection.atEnd(view.state.doc)));
	expect(cellTab(1)(view.state, view.dispatch, view)).toBe(false);
	view.destroy();
});

/** jsdom has no lines: every paragraph is one, and a point is nowhere. */
function withoutLines(view: EditorView): EditorView {
	view.endOfTextblock = () => true;
	view.coordsAtPos = () => ({ left: 0, right: 0, top: 0, bottom: 0 });
	view.posAtCoords = () => null;
	return view;
}
const caretIn = (view: EditorView, text: string) => {
	let pos = 0;
	view.state.doc.descendants((node, at) => {
		if (node.isText && node.text === text) pos = at;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, pos)));
};
const caretText = (view: EditorView) => view.state.selection.$head.parent.textContent;

it('goes up and down in the column and out of the table', () => {
	const view = withoutLines(setup());
	caretIn(view, 'B1');
	expect(cellVertical(1)(view.state, view.dispatch, view)).toBe(true);
	expect(caretText(view)).toBe('B2');
	expect(cellVertical(-1)(view.state, view.dispatch, view)).toBe(true);
	expect(caretText(view)).toBe('B1');
	caretIn(view, 'A2');
	expect(cellVertical(1)(view.state, view.dispatch, view)).toBe(true);
	expect(view.state.selection.$head.depth).toBe(1);
	// Text outside a table, and a caret between two lines of a cell, are the browser's.
	expect(cellVertical(1)(view.state, view.dispatch, view)).toBe(false);
	caretIn(view, 'B1');
	view.endOfTextblock = () => false;
	expect(cellVertical(1)(view.state, view.dispatch, view)).toBe(false);
	view.destroy();
});

it('goes down past every row of a merged cell', () => {
	const { nodes } = schema;
	const merged = nodes.tableCell!.create(
		{ rowspan: 2 },
		nodes.paragraph!.create({ id: 'm' }, schema.text('M')),
	);
	const table = nodes.table!.create({ id: 't' }, [
		nodes.tableRow!.create(null, [merged, cell('b', 'B1')]),
		nodes.tableRow!.create(null, [cell('d', 'B2')]),
		nodes.tableRow!.create(null, [cell('e', 'A3'), cell('f', 'B3')]),
	]);
	const view = withoutLines(
		new EditorView(document.createElement('div'), {
			state: EditorState.create({ doc: nodes.doc!.create(null, [table]), schema }),
		}),
	);
	caretIn(view, 'M');
	cellVertical(1)(view.state, view.dispatch, view);
	expect(caretText(view)).toBe('A3');
	cellVertical(-1)(view.state, view.dispatch, view);
	expect(caretText(view)).toBe('M');
	view.destroy();
});
