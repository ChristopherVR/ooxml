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
import {
	at,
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
import { revisionPolicyAllows } from './revision-policy';
import { insertTable } from './ribbon-commands';
import { executeTableCommand } from './table-commands';

setUpEditors();

let id = 90;
const ins = (author: string, content = '') =>
	`<w:ins w:id="${id++}" w:author="${author}" w:date="2026-01-01T00:00:00Z">${content}</w:ins>`;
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

it('joins a paragraph with a bookmark again, and the bookmark is whole', async () => {
	const marked =
		'<w:p><w:bookmarkStart w:id="1" w:name="_Toc1"/><w:r><w:t>Hello world</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>';
	const { view, save } = await openBody(marked + p('z'), true);
	const edges = async () =>
		(await save()).blocks.map(
			(block) =>
				('bookmarkAnchors' in block &&
					block.bookmarkAnchors?.anchors.map(({ edge, offset }) => `${edge} ${offset}`)) ||
				[],
		);
	const before = await edges();
	expect(before).toEqual([['start 0', 'end 11'], []]);
	select(view, at(view, 'Hello', true));
	insertTable(view, undefined, { rows: 2, columns: 2 });
	expect(shown(await save())).toEqual(SPLIT);
	expect(await edges()).toEqual([['start 0'], [], ['end 6'], []]);
	rejectAllChanges(view);
	expect(shown(await save())).toEqual(WHOLE);
	expect(await edges()).toEqual(before);
});

const row = (content: string) => `<w:tr><w:trPr>${ins('Ada')}</w:trPr>${tc(content)}</w:tr>`;
/** "Hello", its break and two rows by Ada, and with `bob` his tracked text in the second row. */
const byAda = (bob: boolean, props = '', after = p(' world') + p('z')) =>
	p('Hello', `${props}<w:rPr>${ins('Ada')}</w:rPr>`) +
	`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${row(p())}${row(
		bob ? `<w:p>${ins('Bob', '<w:r><w:t>BOB</w:t></w:r>')}</w:p>` : p(),
	)}</w:tbl>${after}`;
const PENDING = ['Hello+', ['+', '+BOB'], ' world', 'z'];

it('asks the policy about the text of others in every row that goes along', async () => {
	const { view, save } = await openBody(byAda(true));
	const { doc } = view.state;
	const parts = collectRevisionRanges(doc).filter(({ author }) => author === 'Ada');
	expect(parts.map(({ kind }) => kind)).toEqual(['paragraphMark', 'insert', 'insert']);
	for (const range of parts) {
		expect(revisionPolicyAllows('own', range, doc, 'Ada')).toBe(false);
		expect(revisionPolicyAllows('any', range, doc, 'Ada')).toBe(true);
	}
	// Reject and Accept All of Ada's changes leave the whole of it, so that it can still be joined.
	rejectAllChanges(view, { authors: ['Ada'] });
	expect(shown(await save())).toEqual(PENDING);
	acceptAllChanges(view, { authors: ['Ada'] });
	expect(shown(await save())).toEqual(PENDING);
	rejectAllChanges(view);
	expect(shown(await save())).toEqual(WHOLE);
});

it('lets the author resolve it where nobody else changed a row', async () => {
	const { view, save } = await openBody(byAda(false));
	const { doc } = view.state;
	for (const range of collectRevisionRanges(doc))
		expect(revisionPolicyAllows('own', range, doc, 'Ada')).toBe(true);
	rejectAllChanges(view, { authors: ['Ada'] });
	expect(shown(await save())).toEqual(WHOLE);
});

it.each([
	['no paragraph follows the table', byAda(false, '', '<w:sectPr/>')],
	['the paragraph ends a section', byAda(false, SECTION)],
])('resolves only the row where %s', async (_name, body) => {
	const { view } = await openBody(body);
	const rows = () =>
		collectRevisionRanges(view.state.doc).filter(({ rowPos }) => rowPos !== undefined);
	rejectRevisionRange(view, rows()[0]!);
	expect(rows()).toHaveLength(1);
	expect(at(view, 'Hello')).toBe(1);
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
