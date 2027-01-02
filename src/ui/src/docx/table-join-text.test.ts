// @vitest-environment jsdom
// Delete at the end of a paragraph before a table, as measured in Word 16.0.20625 with
// `Selection.Delete`: the text goes in front of the first cell's, whose paragraph keeps its own
// formatting, and the cursor is where they meet. With changes tracked Word leaves both alone.
import { undo } from 'prosemirror-history';
import { expect, it } from 'vitest';
import { setUpEditors } from './__fixtures__/picture-stories';
import {
	at,
	FOUR,
	NEXT,
	openBody,
	p,
	SECTION,
	select,
	shown,
	START,
	tbl,
	tc,
} from './__fixtures__/table-stories';
import { keepCells } from './table-navigation';

setUpEditors();

const press = async (body: string, track = false) => {
	const opened = await openBody(body, track);
	const { view } = opened;
	const before = view.state.doc;
	select(view, at(view, 'Before', true));
	expect(keepCells(1)(view.state, view.dispatch)).toBe(true);
	return { ...opened, before };
};
const RIGHT = '<w:jc w:val="right"/>';

it.each<[string, string, (string | string[])[]]>([
	[
		'a table',
		p('One') + p('Before', '<w:jc w:val="center"/>') + tbl(tc(p('A', RIGHT)) + tc(p('B'))) + p('z'),
		['One', ['BeforeA B'], 'z'],
	],
	['an empty cell', p('Before') + tbl(tc(p()) + tc(p('B'))) + p('z'), [['Before B'], 'z']],
	[
		'a merged cell',
		p('Before') + tbl(tc(p('A'), START) + tc(p('B')), tc(p(), NEXT) + tc(p('D'))) + p('z'),
		[['BeforeA^ B', '| D'], 'z'],
	],
])('moves the text in front of %s', async (_name, body, wanted) => {
	const { view, save, before } = await press(body);
	const { $head, empty } = view.state.selection;
	expect([empty, $head.parentOffset]).toEqual([true, 'Before'.length]);
	expect(shown(await save())).toEqual(wanted);
	undo(view.state, view.dispatch);
	expect(view.state.doc.eq(before)).toBe(true);
});

it('keeps the formatting of the paragraph in the cell', async () => {
	const { view } = await press(p('Before') + tbl(tc(p('A', RIGHT)) + tc(p('B'))) + p('z'));
	expect(view.state.selection.$head.parent.attrs.align).toBe('right');
});

it('takes the bookmarks of the text along', async () => {
	const mark = (id: number, name: string, text: string) =>
		`<w:bookmarkStart w:id="${id}" w:name="${name}"/><w:r><w:t>${text}</w:t></w:r><w:bookmarkEnd w:id="${id}"/>`;
	const { view, save, before } = await press(
		`<w:p>${mark(1, 'moved', 'Before')}</w:p>` +
			tbl(tc(`<w:p>${mark(2, 'kept', 'A')}</w:p>`) + tc(p('B'))) +
			p('z'),
	);
	const [table] = (await save()).blocks;
	const [paragraph] = table?.type === 'table' ? table.rows[0]![0]!.paragraphs : [];
	expect(
		paragraph?.bookmarkAnchors?.anchors.map(
			({ name, edge, offset }) => `${name} ${edge} ${offset}`,
		),
	).toEqual(['moved start 0', 'moved end 6', 'kept start 6', 'kept end 7']);
	undo(view.state, view.dispatch);
	expect(view.state.doc.eq(before)).toBe(true);
});

it('goes into the table that the first cell starts with', async () => {
	const { view } = await press(p('Before') + tbl(tc(FOUR + p('x')) + tc(p('y'))) + p('z'));
	expect(view.state.selection.$head.parent.textContent).toBe('BeforeA');
	expect(view.state.selection.$head.depth).toBe(7);
});

it.each([
	['changes are tracked', p('Before') + FOUR + p('z'), true],
	['the paragraph ends a section', p('Before', SECTION) + FOUR + p('z') + SECTION, false],
])('leaves both where they are when %s', async (_name, body, track) => {
	const { view, before } = await press(body, track);
	expect(view.state.doc.eq(before)).toBe(true);
});
