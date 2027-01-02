// @vitest-environment jsdom
// Tracked tables and rows, and what rejecting them leaves, as measured in Word 16.0.20625: a table
// put into a paragraph marks the break before it as inserted, is one change with it, and rejecting
// that joins the paragraph again; an inserted row that only continues merged cells goes again.
import { undo } from 'prosemirror-history';
import { expect, it } from 'vitest';
import {
	acceptAllChanges,
	collectRevisionRanges,
	rejectAllChanges,
	rejectRevisionRange,
	acceptRevisionRange,
} from 'ooxml-core/docx/ui';
import { setUpEditors } from './__fixtures__/picture-stories';
import { at, NEXT, openBody, p, select, shown, START, tbl, tc } from './__fixtures__/table-stories';
import { insertTable } from './ribbon-commands';
import { executeTableCommand } from './table-commands';

setUpEditors();

const WHOLE = ['Hello world', 'z'];
const SPLIT = ['Hello+', ['+ ', '+ '], ' world', 'z'];

async function split() {
	const opened = await openBody(p('Hello world') + p('z'), true);
	select(opened.view, at(opened.view, 'Hello', true));
	insertTable(opened.view, undefined, { rows: 2, columns: 2 });
	expect(shown(await opened.save())).toEqual(SPLIT);
	return opened;
}

it.each(['paragraphMark', 'row'])('rejects a table in a paragraph from its %s', async (from) => {
	const { view, save } = await split();
	const range = collectRevisionRanges(view.state.doc).find((item) =>
		from === 'row' ? item.rowPos !== undefined : item.kind === from,
	)!;
	rejectRevisionRange(view, range);
	expect(shown(await save())).toEqual(WHOLE);
	undo(view.state, view.dispatch);
	expect(shown(await save())).toEqual(SPLIT);
	acceptRevisionRange(view, range);
	expect(shown(await save())).toEqual(['Hello', [' ', ' '], ' world', 'z']);
});

it('rejects and accepts it with all changes', async () => {
	const { view, save } = await split();
	rejectAllChanges(view);
	expect(shown(await save())).toEqual(WHOLE);
	undo(view.state, view.dispatch);
	acceptAllChanges(view);
	expect(shown(await save())).toEqual(['Hello', [' ', ' '], ' world', 'z']);
});

it('joins the paragraph that a pasted table divided', async () => {
	const { view, save } = await openBody(p('Hello world') + p('z'), true);
	select(view, at(view, 'Hello', true));
	view.pasteHTML(
		'<table><tr><td>1</td><td>2</td></tr></table>',
		new Event('paste') as ClipboardEvent,
	);
	expect(shown(await save())).toEqual(['Hello+', ['+1 2'], ' world', 'z']);
	rejectAllChanges(view);
	expect(shown(await save())).toEqual(WHOLE);
});

it('takes a rejected row away that only continues merged cells', async () => {
	const merged = tbl(tc(p('A'), START) + tc(p('B'), START), tc(p(), NEXT) + tc(p(), NEXT));
	const { view, save } = await openBody(merged + p('z'), true);
	select(view, at(view, 'A'));
	executeTableCommand(view, 'rowAfter');
	expect(shown(await save())).toEqual([['A^ B^', '+| |', '| |'], 'z']);
	rejectAllChanges(view);
	expect(shown(await save())).toEqual([['A^ B^', '| |'], 'z']);
});
