// @vitest-environment jsdom
import { expect, it } from 'vitest';
import { undo } from 'prosemirror-history';
import { loadDocx } from 'ooxml-core/docx';
import { modelToDoc } from './model-adapter';
import { bodyStory } from './vba-story';
import { setup, mark, original } from './__fixtures__/vba-table';

const table = 'Dim t As Table\nSet t=ActiveDocument.Tables(1)\n';
it.each([
	['t.Range', '1111', '0000'],
	['t.Rows(1).Range', '1100', '0011'],
	['ActiveDocument.Range(1,3)', '1100', '1011'],
	['ActiveDocument.Range(3,6)', '0110', '1101'],
	['ActiveDocument.Content', '1111', '0000'],
])('matches Word paragraph and character bounds on %s', async (expr, alignment, bold) => {
	const { run, doc, view, save } = await setup();
	const initial = view.state.selection;
	const output = await run(
		table +
			`Dim r As Range, c As Cell
Set r = ${expr}
r.ParagraphFormat.Alignment = wdAlignParagraphCenter
r.Font.Bold = False
Debug.Print t.Range.ParagraphFormat.Alignment
Debug.Print t.Range.Font.Bold
For Each c In t.Range.Cells
Debug.Print c.Range.ParagraphFormat.Alignment & "/" & c.Range.Font.Bold
Next c`,
	);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: [
			alignment === '1111' ? '1' : '9999999',
			bold === '0000' ? '0' : '9999999',
			...[...alignment].map((value, i) => value + '/' + (bold[i] === '1' ? '-1' : '0')),
		],
	});
	expect(view.state.selection.eq(initial)).toBe(true);
	const reopened = modelToDoc((await loadDocx(await save())).model);
	expect(bodyStory(reopened).text).toBe(original);
	for (const [i, c] of reopened.firstChild!.children.flatMap((row) => row.children).entries()) {
		expect(c.firstChild!.attrs.align === 'center').toBe(alignment[i] === '1');
		expect(c.firstChild!.firstChild!.marks.some((m) => m.type.name === 'bold')).toBe(
			bold[i] === '1',
		);
	}
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.eq(doc)).toBe(true);
});

it('formats both sides of an ordinary table and its cells in one undoable transaction', async () => {
	const { run, doc, view, save } = await setup('surrounded');
	expect(
		await run(
			table +
				`ActiveDocument.Content.ParagraphFormat.SpaceAfter = 5
Debug.Print ActiveDocument.Content.ParagraphFormat.SpaceAfter
Debug.Print t.Rows(2).Range.ParagraphFormat.SpaceAfter`,
		),
	).toMatchObject({ result: { ok: true }, lines: ['5', '5'] });
	const reopened = modelToDoc((await loadDocx(await save())).model);
	const values: number[] = [];
	reopened.descendants((node) => {
		if (node.type.name === 'paragraph') values.push(node.attrs.spacingAfterTwips);
	});
	expect(values).toEqual([100, 100, 100, 100, 100, 100]);
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.eq(doc)).toBe(true);
});

it.each(['merge', 'vertical', 'trailing'])(
	'preserves logical markers and %s layout after selecting and formatting a table',
	async (mode) => {
		const { run, doc, view, save } = await setup(mode);
		const initial = bodyStory(doc).text;
		const output = await run(
			table +
				`t.Select
Selection.ParagraphFormat.SpaceBefore = 3
Selection.Font.Italic = True
Debug.Print Selection.Text
Debug.Print Selection.Font.Italic
Debug.Print Selection.ParagraphFormat.SpaceBefore
Debug.Print Selection.Cells.Count`,
		);
		expect(output).toMatchObject({
			result: { ok: true },
			lines: [initial.slice(0, -1), '-1', '3', '3'],
		});
		const reopened = modelToDoc((await loadDocx(await save())).model);
		expect(bodyStory(reopened).text).toBe(initial);
		expect(bodyStory(reopened).tables()).toEqual(bodyStory(doc).tables());
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(view.state.doc.eq(doc)).toBe(true);
	},
);

it('keeps a row selection including its hidden end marker through formatting', async () => {
	const { run } = await setup();
	expect(
		await run(
			table +
				`t.Rows(2).Select
Selection.Font.Size = 14
Selection.ParagraphFormat.SpaceAfter = 5
Debug.Print Selection.Start
Debug.Print Selection.End
Debug.Print Selection.Text
Debug.Print t.Range.ParagraphFormat.SpaceAfter = wdUndefined`,
		),
	).toMatchObject({
		result: { ok: true },
		lines: ['5', '10', 'C' + mark + 'D' + mark + mark, 'True'],
	});
});

it.each(['nested', 'gap', 'control', 'readonly', 'tracked', 'protected', 'collab'])(
	'preflights %s tables before changing any paragraph or run',
	async (mode) => {
		const { run, doc, view } = await setup(mode);
		for (const command of ['ParagraphFormat.SpaceAfter = 4', 'Font.Bold = False']) {
			expect((await run(table + 't.Range.' + command)).result.ok).toBe(false);
			expect(view.state.doc).toBe(doc);
		}
		expect(undo(view.state, view.dispatch)).toBe(false);
	},
);

it('continues to reject text edits across two cells and formatting a row marker alone', async () => {
	const { run, doc, view } = await setup();
	for (const body of [
		'ActiveDocument.Range(0,3).Text = "oops"',
		'ActiveDocument.Range(4,5).ParagraphFormat.Alignment = 1',
		'ActiveDocument.Range(4,5).Font.Bold = False',
	]) {
		expect((await run(body)).result).toMatchObject({ ok: false, error: { number: 4605 } });
		expect(view.state.doc).toBe(doc);
	}
});
