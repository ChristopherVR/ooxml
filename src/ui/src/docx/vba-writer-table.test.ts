// @vitest-environment jsdom
import { expect, it } from 'vitest';
import { undo } from 'prosemirror-history';
import { loadDocx } from 'ooxml-core/docx';
import { modelToDoc } from './model-adapter';
import { bodyStory } from './vba-story';
import { setup, mark, original } from './__fixtures__/vba-table';

const open =
	'Dim t As Object, c As Object\nSet t = ThisComponent.TextTables.getByIndex(0)\nSet c=t.createCursorByCellName("A1")\n';

it('accepts table cursor methods as Basic statements', async () => {
	const { run } = await setup();
	const output = await run(
		open +
			`Call c.gotoCellByName("B1", True)
If c.mergeRange() Then Call c.splitRange(1, False)
Debug.Print t.Columns.Count
Debug.Print Len(t.getCellByName("B1").String)`,
		'writer',
	);
	expect(output).toMatchObject({ result: { ok: true }, lines: ['2', '0'] });
});

it('navigates, expands, wraps and clamps an independent Writer table cursor without changing the editor', async () => {
	const { run, view, doc } = await setup();
	const before = view.state.selection;
	const output = await run(
		open +
			[
				'Debug.Print c.goRight(1, True)',
				'Debug.Print c.getRangeName()',
				'Debug.Print c.goDown(1, True)',
				'Debug.Print c.RangeName',
				'Debug.Print c.goLeft(1,False)',
				'Debug.Print c.RangeName',
				'Debug.Print c.goLeft(1,False)',
				'Debug.Print c.RangeName',
				'Debug.Print c.goRight(12, False)',
				'Debug.Print c.RangeName',
				'Debug.Print c.gotoCellByName("Z9",False)',
				'c.gotoStart True',
				'Debug.Print c.RangeName',
				'c.gotoEnd False',
				'Debug.Print c.RangeName',
				'Debug.Print c.goUp(1, True)',
				'Debug.Print c.RangeName',
			].join('\n'),
		'writer',
	);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: [
			'True',
			'A1:B1',
			'True',
			'A1:B2',
			'True',
			'A2',
			'True',
			'B1',
			'False',
			'B2',
			'False',
			'A1:B2',
			'B2',
			'True',
			'B1:B2',
		],
	});
	expect(view.state.doc).toBe(doc);
	expect(view.state.selection).toBe(before);
});

it.each([
	['B1', 'False', 'A\rB', original.replace('A' + mark + 'B', 'A\rB' + mark)],
	[
		'A2',
		'True',
		'A\rC',
		original.replace('A', 'A\rC').replace(mark + mark + 'C' + mark, mark + mark + mark),
	],
])(
	'merges to %s then splits, retaining all Writer paragraphs in the first cell',
	async (dest, stacked, combined, after) => {
		const { run, save, view, doc } = await setup();
		const output = await run(
			open +
				[
					'Debug.Print c.gotoCellByName("' + dest + '",True)',
					'Debug.Print c.mergeRange()',
					'Debug.Print c.RangeName',
					'Debug.Print ActiveDocument.Tables(1).Range.Cells.Count',
					'Debug.Print c.splitRange(1,' + stacked + ')',
					'Debug.Print c.RangeName',
					'Debug.Print ActiveDocument.Tables(1).Range.Cells.Count',
					'Debug.Print t.getCellByName("A1").String',
					'Debug.Print Len(t.getCellByName("' + dest + '").String)',
				].join('\n'),
			'writer',
		);
		expect(output).toMatchObject({
			result: { ok: true },
			lines: ['True', 'True', 'A1', '3', 'True', 'A1', '4', combined.replace('\r', '\n'), '0'],
		});
		const reopened = modelToDoc((await loadDocx(await save())).model);
		expect(bodyStory(reopened).text).toBe(after);
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(
			view.state.doc.firstChild?.firstChild?.firstChild?.attrs[
				dest === 'B1' ? 'colspan' : 'rowspan'
			],
		).toBe(2);
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(view.state.doc.eq(doc)).toBe(true);
	},
);

it('interprets splitRange count as additional cells and refreshes the cursor', async () => {
	const { run, save } = await setup();
	const output = await run(
		open +
			'Debug.Print c.splitRange(2,False)\nDebug.Print t.Columns.Count\nDebug.Print c.goRight(3,False)\nDebug.Print c.RangeName',
		'writer',
	);
	expect(output).toMatchObject({ result: { ok: true }, lines: ['True', '4', 'True', 'D1'] });
	expect(bodyStory(modelToDoc((await loadDocx(await save())).model)).text).toBe(
		original.replace('B', mark + mark + 'B'),
	);
});

it.each([
	['plain', 'Debug.Print c.goLeft(-1,True)', 5],
	['plain', 'Debug.Print c.splitRange(0,True)', 5],
	['plain', 'Debug.Print c.splitRange(63,False)', 5],
	['plain', 'Debug.Print c.goRight(1,True)\nDebug.Print c.splitRange(1,False)', 445],
	['vertical', 'Debug.Print c.goDown(1,True)', 445],
	['hidden', 'Debug.Print c.splitRange(1,True)', 4605],
	['protected', 'Debug.Print c.gotoCellByName("A2",True)\nDebug.Print c.mergeRange()', 70],
	['readonly', 'Debug.Print c.splitRange(1,False)', 70],
] as const)('rejects unsupported or unsafe %s actions (%#)', async (mode, action, number) => {
	const { run, view, doc } = await setup(mode);
	expect(await run(open + action, 'writer')).toMatchObject({
		result: { ok: false, error: { number } },
	});
	expect(view.state.doc).toBe(doc);
	expect(undo(view.state, view.dispatch)).toBe(false);
});
