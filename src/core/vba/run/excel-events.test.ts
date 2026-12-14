import { afterEach, expect, it } from 'vitest';
import type { CellRange } from '../../xlsx/address';
import { VbaHostObjects } from './host-objects';
import { excelVbaHost, type VbaWorksheetPort } from './office-excel';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

const A1 = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
const B2 = { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } };
let runner: VbaRunner;
afterEach(() => runner?.dispose());

async function setup(body = '') {
	const objects = new VbaHostObjects();
	let active = 0;
	let selection: readonly CellRange[] = [A1];
	const sheets = ['Data', 'Other'].map((name, i): VbaWorksheetPort => ({
		name,
		codeName: 'Sheet' + (i + 1),
		identity: {},
		activate() {
			active = i;
			selection = [A1];
		},
		select(first, _activate, areas) {
			selection = areas ?? [first];
		},
		read: () => null,
		write() {},
	}));
	const host = excelVbaHost({
		name: () => 'Events.xlsm',
		readOnly: () => false,
		sheets: () => sheets.map((s) => ({ ...s })),
		activeSheet: () => active,
		selection: () => selection,
	})(objects);
	const lines: string[] = [];
	runner = new VbaRunner({ start: channel, objects, debug: (s) => lines.push(s.trim()) });
	const handlers = `Private Sub Worksheet_SelectionChange(ByVal Target As Range)
Debug.Print "Select " & Target.Address
End Sub
Private Sub Worksheet_Activate()
Debug.Print "Activate " & Me.Name
End Sub
Private Sub Worksheet_Deactivate()
Debug.Print "Deactivate " & Me.Name
End Sub
Private Sub Worksheet_Change(ByVal Target As Range)
Debug.Print "Edit " & Target.Address
End Sub`;
	const workbook = `Private Sub Workbook_SheetActivate(ByVal Sh As Object)
Debug.Print "On " & Sh.Name
End Sub
Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
Debug.Print "Off " & Sh.Name
End Sub
Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
Debug.Print Sh.Name & " " & Target.Address
End Sub
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
Debug.Print "Changed " & Sh.Name & " " & Target.Address
End Sub`;
	const docs = [
		['ThisWorkbook', 'Workbook', workbook],
		['Sheet1', 'Worksheet', handlers],
		['Sheet2', 'Worksheet', handlers],
	] as const;
	const result = await runner.load({
		...host,
		documentObjects: docs.map(([module, cls]) => ({
			module,
			object: host.documentObject!(module, cls)!,
		})),
		modules: [
			...docs.map(([name, , source]) => ({ name, kind: 'document' as const, source })),
			{ name: 'Main', kind: 'standard', source: 'Sub GoNow()\n' + body + '\nEnd Sub' },
		],
	});
	expect(result.diagnostics).toEqual([]);
	return { lines, objects, events: host.worksheetEvents!, sheet: sheets[0]!.identity! };
}

it('completes worksheet then workbook events before resuming the selecting macro', async () => {
	const { lines } = await setup(`Range("A1").Select
Range("B2,C3").Select
Range("B2,C3").Select
Worksheets(2).Activate
Worksheets(2).Select
Range("D4").Activate
Debug.Print "resumed"`);
	expect(await runner.run('Main.GoNow')).toMatchObject({ ok: true });
	expect(lines).toEqual([
		'Select $B$2,$C$3',
		'Data $B$2,$C$3',
		'Deactivate Data',
		'Off Data',
		'Activate Other',
		'On Other',
		'Select $D$4',
		'Other $D$4',
		'resumed',
	]);
});

it('resolves editor actions by worksheet identity without leaking them into host replies', async () => {
	const { lines, events, sheet, objects } = await setup();
	expect(events({ kind: 'Activate', sheet: {} })).toEqual([]);
	for (const action of [
		{ kind: 'Change', sheet, areas: [B2, B2] },
		{ kind: 'SelectionChange', sheet, areas: [A1] },
		{ kind: 'Deactivate', sheet },
	] as const) {
		const handlers = events(action);
		expect(handlers).toHaveLength(2);
		expect(objects.takeEvents()).toEqual([]);
		for (const { module, event, args } of handlers)
			expect(await runner.fireEvent(module, event, args)).toMatchObject({ ok: true });
	}
	expect(lines).toEqual([
		'Edit $B$2',
		'Changed Data $B$2',
		'Select $A$1',
		'Data $A$1',
		'Deactivate Data',
		'Off Data',
	]);
});

it('respects EnableEvents for both editor and macro actions', async () => {
	const { lines, events, sheet } = await setup(`Application.EnableEvents = False
Range("B2").Select
Worksheets(2).Activate`);
	expect(await runner.run('GoNow')).toMatchObject({ ok: true });
	expect(events({ kind: 'Change', sheet, areas: [B2] })).toEqual([]);
	expect(lines).toEqual([]);
});
