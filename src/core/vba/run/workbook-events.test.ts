import { afterEach, expect, it } from 'vitest';
import { VbaHostObjects } from './host-objects';
import { excelVbaHost } from './office-excel';
import { VbaRunner } from './runner';
import { channel } from './test-channel';
import type { VbaWorkbookEvent } from './excel-events';

let runner: VbaRunner;
afterEach(() => runner?.dispose());

const handlers = `Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
Debug.Print "Saving " & SaveAsUI
Cancel = SaveAsUI
End Sub
Private Sub Workbook_AfterSave(ByVal Success As Boolean)
Debug.Print "Saved " & Success
End Sub
Private Sub Workbook_BeforeClose(Cancel As Boolean)
Debug.Print "Closing " & Cancel
Cancel = True
End Sub`;

async function workbook(code: string) {
	const objects = new VbaHostObjects();
	const host = excelVbaHost({
		name: () => 'Events.xlsm',
		codeName: () => 'MonthlyReport',
		readOnly: () => false,
		activeSheet: () => 0,
		sheets: () => [],
	})(objects);
	const lines: string[] = [];
	runner = new VbaRunner({ start: channel, objects, debug: (s) => lines.push(s.trim()) });
	const module = 'MonthlyReport';
	const loaded = await runner.load({
		...host,
		documentObjects: [{ module, object: host.documentObject!(module, 'Workbook')! }],
		modules: [
			{ name: module, kind: 'document', source: code },
			{
				name: 'Main',
				kind: 'standard',
				source: 'Sub Quiet()\nApplication.EnableEvents = False\nEnd Sub',
			},
		],
	});
	expect(loaded.diagnostics).toEqual([]);
	const fire = async (action: VbaWorkbookEvent) => {
		const [entry] = host.workbookEvents!(action);
		if (!entry) return;
		expect(entry.module).toBe(module);
		const result = await runner.fireEvent(entry.module, entry.event, entry.args);
		expect(result).toMatchObject({ ok: true });
		return result.args;
	};
	return { fire, lines };
}

it('delivers typed save and close arguments to a renamed workbook and returns Cancel ByRef', async () => {
	const { fire, lines } = await workbook(handlers);
	const yes = { t: 'boolean', v: true };
	const no = { t: 'boolean', v: false };
	expect(await fire({ kind: 'BeforeSave', saveAsUI: true })).toEqual([yes, yes]);
	expect(await fire({ kind: 'BeforeSave', saveAsUI: false })).toEqual([no, no]);
	expect(await fire({ kind: 'AfterSave', success: true })).toEqual([yes]);
	expect(await fire({ kind: 'AfterSave', success: false })).toEqual([no]);
	expect(await fire({ kind: 'BeforeClose' })).toEqual([yes]);
	expect(lines).toEqual([
		'Saving True',
		'Saving False',
		'Saved True',
		'Saved False',
		'Closing False',
	]);
});

it('honors EnableEvents and ignores unrelated document procedures', async () => {
	const { fire, lines } = await workbook(
		handlers.replace('Workbook_BeforeClose', 'Other_BeforeClose'),
	);
	expect(await fire({ kind: 'BeforeClose' })).toBeUndefined();
	expect(await runner.run('Quiet')).toMatchObject({ ok: true });
	expect(await fire({ kind: 'BeforeSave', saveAsUI: false })).toBeUndefined();
	expect(await fire({ kind: 'AfterSave', success: true })).toBeUndefined();
	expect(lines).toEqual([]);
});
