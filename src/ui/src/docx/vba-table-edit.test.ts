// @vitest-environment jsdom
import { expect, it } from 'vitest';
import { undo, redo } from 'prosemirror-history';
import { loadDocx } from 'ooxml-core/docx';
import { modelToDoc } from './model-adapter';
import { bodyStory } from './vba-story';
import { setup, mark, original } from './__fixtures__/vba-table';

const open = 'Dim t As Table, c As Cell\nSet t=ActiveDocument.Tables(1)\nSet c=t.Cell(1,1)\n';
const horizontal = original.replace('A' + mark + 'B', 'A\rB');
const vertical = original
	.replace('A', 'A\rC')
	.replace(mark + mark + 'C' + mark, mark + mark + mark);

it.each([
	['1,2', horizontal, 'colspan'],
	['2,1', vertical, 'rowspan'],
] as const)(
	'merges to (%s) using an explicit cell pair, preserving paragraphs, independent selection and undo',
	async (destination, expected, property) => {
		const { doc, view, run, save } = await setup('surrounded');
		const start = view.state.selection;
		const output = await run(
			open +
				'Debug.Print t.Range.Cells.Count\nc.Merge MergeTo:=t.Cell(' +
				destination +
				')\n' +
				'Debug.Print t.Range.Cells.Count\nDebug.Print c.Range.Text\nDebug.Print Selection.Start',
		);
		expect(output).toMatchObject({
			result: { ok: true },
			lines: ['4', '3', expected.slice(0, expected.indexOf(mark) + 2), '0'],
		});
		expect(view.state.selection.eq(start)).toBe(true);
		const reopened = modelToDoc((await loadDocx(await save())).model);
		expect(bodyStory(reopened).text).toBe('Before\r' + expected.slice(0, -1) + 'After\r');
		expect(reopened.child(1).firstChild?.firstChild?.attrs[property]).toBe(2);
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(view.state.doc.eq(doc)).toBe(true);
		expect(redo(view.state, view.dispatch)).toBe(true);
		expect(bodyStory(view.state.doc).text).toBe(bodyStory(reopened).text);
	},
);

it('splits a merged cell by named argument, distributes paragraphs, reopens and undoes each command', async () => {
	const { view, doc, save, run } = await setup();
	const output = await run(
		open +
			'c.Merge t.Cell(1,2)\nDebug.Print c.Range.Text\nc.Split NumColumns:=2\n' +
			'Debug.Print t.Uniform\nDebug.Print c.Range.Text\nDebug.Print c.Next.Range.Text',
	);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: ['A\rB' + mark, 'True', 'A' + mark, 'B' + mark],
	});
	const reopened = modelToDoc((await loadDocx(await save())).model);
	expect(bodyStory(reopened).text).toBe(original);
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(bodyStory(view.state.doc).text).toBe(horizontal);
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.eq(doc)).toBe(true);
});

it('adds columns to a single cell, then changes text using the live table', async () => {
	const { save, run } = await setup();
	expect(
		await run(open + 'c.Split 1,2\nDebug.Print t.Columns.Count\nt.Cell(1,2).Range.Text = "New"'),
	).toMatchObject({ result: { ok: true }, lines: ['3'] });
	expect(bodyStory(modelToDoc((await loadDocx(await save())).model)).text).toBe(
		original.replace('B', 'New' + mark + 'B'),
	);
});

it.each([
	['plain', 'c.Merge c', 4605],
	['plain', 't.Cell(1,2).Merge t.Cell(2,1)', 4605],
	['plain', 'c.Merge t.Cell(2,2).Range', 13],
	['plain', 'c.Split 0,1', 4608],
	['plain', 'c.Split 63,63', 4608],
	['two', 'c.Merge ActiveDocument.Tables(2).Cell(1,1)', 4605],
	['hidden', 'c.Split 2,1', 4605],
	['control', 'c.Merge t.Cell(1,2)', 4605],
	['tracked', 'c.Merge t.Cell(1,2)', 70],
	['protected', 'c.Split 1,2', 70],
	['collab', 'c.Split 1,2', 70],
	['readonly', 'c.Merge t.Cell(1,2)', 70],
] as const)('guards %s documents for %s', async (mode, body, number) => {
	const { doc, view, run } = await setup(mode);
	const before = view.state.selection;
	expect(await run(open + body)).toMatchObject({ result: { ok: false, error: { number } } });
	expect(view.state.doc).toBe(doc);
	expect(view.state.selection).toBe(before);
	expect(undo(view.state, view.dispatch)).toBe(false);
});

it.each(['Set x=t.Cell(1,2)', 'Set x=t.Rows(1)', 'Set x=t.Cell(1,2).Range'])(
	'invalidates stale handles after a structural edit: %s',
	async (init) => {
		const { run, view } = await setup();
		const op = init.endsWith('Range') ? 'x.Text' : 'x.Range.Text';
		const output = await run(
			open + 'Dim x As Object\n' + init + '\nc.Merge t.Cell(1,2)\n' + op + ' = "wrong"',
		);
		expect(output.result).toMatchObject({ ok: false, error: { number: 5825 } });
		expect(bodyStory(view.state.doc).text).toBe(horizontal);
	},
);

it('reopens a table split into rows, preserving vertically spanned neighbours', async () => {
	const { run, save, view, doc } = await setup();
	expect(
		await run(
			open +
				'c.Split NumRows:=2\nDebug.Print t.Rows.Count\nDebug.Print t.Range.Cells.Count\n' +
				't.Cell(2,1).Range.Text = "Inserted"',
		),
	).toMatchObject({ result: { ok: true }, lines: ['3', '5'] });
	const reopened = modelToDoc((await loadDocx(await save())).model);
	expect(bodyStory(reopened).text).toBe(
		original.replace('C', 'Inserted' + mark + mark + mark + 'C'),
	);
	expect(reopened.firstChild?.firstChild?.lastChild?.attrs.rowspan).toBe(2);
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.eq(doc)).toBe(true);
});

it('keeps a later range live across a vertical merge and restores existing cells by splitting', async () => {
	const { run, save } = await setup('surrounded');
	expect(
		await run(
			open +
				'Dim r As Range\nSet r=ActiveDocument.Range(17,22)\n' +
				'c.Merge t.Cell(2,1)\nDebug.Print r.Text\nc.Split NumRows:=2\n' +
				'Debug.Print t.Uniform\nDebug.Print t.Range.Cells.Count\nDebug.Print r.Text',
		),
	).toMatchObject({ result: { ok: true }, lines: ['After', 'True', '4', 'After'] });
	const reopened = modelToDoc((await loadDocx(await save())).model);
	expect(reopened.child(1).firstChild?.firstChild?.attrs.rowspan).toBe(1);
	expect(bodyStory(reopened).text).toBe('Before\r' + vertical.slice(0, -1) + 'After\r');
});
