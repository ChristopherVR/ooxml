import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { MessageChannel } from 'node:worker_threads';
import { readVbaProject, saveVbaProject } from 'ooxml-core/vba';
import { excelVbaHost, type VbaOfficeHost, type VbaWorksheetPort } from 'ooxml-core/vba/run';
import { startVbaWorker, type VbaWorkerEndpoint } from 'ooxml-core/vba/worker';
import { afterEach, describe, expect, it } from 'vitest';
import { formProject } from '../../../../core/vba/test-support/form-workbook';
import { readVbaProjectBin } from 'ooxml-core/vba';
import {
	VBA_MACROS_EVENTS,
	VBA_TRUST_EVENTS,
	type OfficeUiVbaEditor,
	type OfficeUiVbaMacrosDialog,
} from '../index';
import { VBA_EDITOR_EVENTS } from '../editor/editor-base';
import { VbaDocumentSession } from './index';

const fixture = resolve('../core/vba/__fixtures__/vba-excel.xlsm');
const sessions: VbaDocumentSession[] = [];

afterEach(() => {
	for (const session of sessions.splice(0)) session.dispose();
	document.body.replaceChildren();
});

function mount(host?: VbaOfficeHost, readOnly = () => false) {
	let starts = 0;
	let edits = 0;
	const notices = document.createElement('div');
	document.body.append(notices);
	const session = new VbaDocumentSession({
		product: 'excel',
		appName: 'Microsoft Excel',
		dialogs: document.body,
		notices,
		fileName: () => 'Book.xlsm',
		locale: () => 'en',
		readOnly,
		...(host ? { officeHost: () => host } : {}),
		onChange: () => {
			edits++;
		},
		onNotice: () => undefined,
		startWorker: () => {
			starts++;
			const { port1, port2 } = new MessageChannel();
			startVbaWorker(port2 as unknown as VbaWorkerEndpoint);
			return {
				postMessage: (message) => port1.postMessage(message),
				onMessage: (listener) => {
					port1.on('message', listener);
					return () => {
						port1.off('message', listener);
					};
				},
				terminate: () => {
					port1.close();
					port2.close();
				},
			};
		},
	});
	sessions.push(session);
	return { session, notices, starts: () => starts, edits: () => edits };
}

describe('VBA document sessions', () => {
	it.each([false, true])(
		'opens the saved form after consent and serializes typing before a click (modal=%s)',
		async (modal) => {
			const cells: unknown[] = [];
			const sheet: VbaWorksheetPort = {
				name: 'Sheet1',
				codeName: 'Sheet1',
				read: () => null,
				write(area, values) {
					cells.push([area.start.row, area.start.col, values[0]?.[0]]);
				},
			};
			const { session, notices, starts } = mount(
				excelVbaHost({
					name: () => 'Form.xlsm',
					readOnly: () => false,
					activeSheet: () => 0,
					sheets: () => [sheet],
				}),
			);
			const read = readVbaProjectBin(formProject({ modal }), { host: 'excel' });
			await session.loadResult(async () => read);
			const find = () => document.querySelector('office-ui-vba-user-form');
			expect(session.runAssignedMacro('ShowForm')).toBe(true);
			expect(starts()).toBe(0);
			expect(find()).toBeNull();
			notices
				.querySelector('office-ui-vba-trust-bar')!
				.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
			expect(starts()).toBe(0);
			expect(session.runAssignedMacro('ShowForm')).toBe(true);
			await expect.poll(find).not.toBeNull();
			const root = find()!.shadowRoot!;
			expect(root.querySelector('dialog')?.getAttribute('aria-modal')).toBe(String(modal));
			expect(root.querySelector('h2')?.textContent).toBe('Contact details');
			const text = root.querySelector<HTMLInputElement>('input[type=text]')!;
			expect(text.value).toBe('Guest');
			for (const value of ['E', 'El', 'Eli', 'Elise']) {
				text.value = value;
				text.dispatchEvent(new Event('input'));
			}
			root.querySelector<HTMLInputElement>('input[type=checkbox]')!.click();
			root.querySelector<HTMLButtonElement>('.body button')!.click();
			await expect.poll(() => cells).toEqual([[1, 1, 'Elise']]);
			await expect.poll(find).toBeNull();
			expect(starts()).toBe(1);
		},
	);
	it('keeps form captions as text and drops controls and queued clicks on document replacement', async () => {
		const { session, notices, starts } = mount();
		const read = readVbaProjectBin(
			formProject({
				code: 'Private Sub UserForm_Initialize()\r\nMe.Caption = "<strong>Text</strong>"\r\nSubmit.Enabled = False\r\nConfirmed.Visible = False\r\nEnd Sub',
			}),
			{ host: 'excel' },
		);
		await session.loadResult(async () => read);
		notices
			.querySelector('office-ui-vba-trust-bar')!
			.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
		expect(session.runAssignedMacro('ShowForm')).toBe(true);
		const find = () => document.querySelector('office-ui-vba-user-form');
		await expect.poll(find).not.toBeNull();
		const root = find()!.shadowRoot!;
		expect(root.querySelector('h2')?.textContent).toBe('<strong>Text</strong>');
		expect(root.querySelector('strong')).toBeNull();
		expect(root.querySelector<HTMLButtonElement>('.body button')?.disabled).toBe(true);
		expect(root.querySelector('input[type=checkbox]')).toBeNull();
		await session.loadResult(async () => read);
		expect(find()).toBeNull();
		root.querySelector<HTMLButtonElement>('.close')!.click();
		expect(notices.querySelector('office-ui-vba-trust-bar')).not.toBeNull();
		expect(starts()).toBe(1);
	});
	it('gates editor changes on consent and delivers them in order without echoing macro writes', async () => {
		const read = await readVbaProject(new Uint8Array(readFileSync(fixture)));
		if (read.status !== 'ok') throw new Error('Expected Excel VBA fixture');
		read.project.setModuleCode('Module1', 'Sub Hello()\r\nEnd Sub');
		read.project.setModuleCode(
			'ThisWorkbook',
			`Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
Debug.Print "book " & Sh.Name & " " & Target.Address
End Sub`,
		);
		read.project.setModuleCode(
			'Sheet1',
			`Private Sub Worksheet_Change(ByVal Target As Range)
Debug.Print "edit " & Target.Address
If Target.Row = 1 Then Range("B2").Value2 = 42
End Sub
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
Debug.Print "selected " & Target.Address
End Sub
Private Sub Worksheet_Activate()
Debug.Print "activated"
End Sub`,
		);
		let readOnly = false;
		const origin = { row: 0, col: 0 };
		const area = { start: origin, end: origin };
		const sheet: VbaWorksheetPort = {
			name: 'Sales',
			codeName: 'Sheet1',
			read: () => null,
			write(range) {
				session.worksheetEvent({ kind: 'Change', sheet, areas: [range] });
			},
		};
		const host = excelVbaHost({
			name: () => 'Test.xlsm',
			readOnly: () => readOnly,
			activeSheet: () => 0,
			sheets: () => [sheet],
		});
		const { session, notices, starts } = mount(host, () => readOnly);
		await session.loadResult(async () => read);
		session.openEditor();
		const editor = document.querySelector<OfficeUiVbaEditor>('office-ui-vba-editor')!;
		const change = () => session.worksheetEvent({ kind: 'Change', sheet, areas: [area] });
		change();
		expect(starts()).toBe(0);
		notices
			.querySelector('office-ui-vba-trust-bar')!
			.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
		readOnly = true;
		change();
		expect(starts()).toBe(0);
		readOnly = false;
		change();
		session.worksheetEvent({ kind: 'SelectionChange', sheet, areas: [area] });
		session.worksheetEvent({ kind: 'Activate', sheet });
		await expect.poll(() => editor.immediateLines.join('\n')).toContain('activated');
		expect(
			editor.immediateLines
				.join('\n')
				.split(/\s*\r?\n\s*/)
				.filter(Boolean),
		).toEqual([
			'edit $A$1',
			'edit $B$2',
			'book Sales $B$2',
			'book Sales $A$1',
			'selected $A$1',
			'activated',
		]);
		expect(starts()).toBe(1);
		await session.loadResult(async () => read);
		change();
		expect(starts()).toBe(1);
	});

	it('runs open macros only after enabling the current document', async () => {
		const bytes = new Uint8Array(readFileSync(fixture));
		const read = await readVbaProject(bytes);
		if (read.status !== 'ok') throw new Error('Expected Excel VBA fixture');
		read.project.setModuleCode(
			'Module1',
			'Sub Auto_Open()\r\nDebug.Print "opened"\r\nEnd Sub\r\nSub Hello()\r\nDebug.Print "hello"\r\nEnd Sub\r\n',
		);
		const { bytes: withMacro } = await saveVbaProject(bytes, read.project);
		const { session, notices, starts } = mount();
		await session.load(withMacro);
		session.openMacros();
		session.openEditor();
		const macroDialog = document.querySelector<OfficeUiVbaMacrosDialog>(
			'office-ui-vba-macros-dialog',
		);
		const editor = document.querySelector<OfficeUiVbaEditor>('office-ui-vba-editor');
		expect(macroDialog?.model.canRun).toBe(false);
		const hello = macroDialog?.model.macros.find((macro) => macro.name === 'Hello');
		expect(hello?.qualifiedName).toBe('Module1.Hello');
		macroDialog?.dispatchEvent(
			new CustomEvent(VBA_MACROS_EVENTS.run, { detail: { macro: hello } }),
		);
		expect(starts()).toBe(0);
		const editorTrust = editor?.querySelector('office-ui-vba-trust-bar');
		expect(editorTrust).not.toBeNull();
		editor?.dispatchEvent(
			new CustomEvent(VBA_EDITOR_EVENTS.run, { detail: { module: 'Module1', procedure: 'Hello' } }),
		);
		expect(starts()).toBe(0);
		editorTrust?.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
		await expect.poll(() => editor?.immediateLines.join('\n')).toContain('opened');
		await expect.poll(() => macroDialog?.model.canRun).toBe(true);
		expect(starts()).toBe(1);
		expect(editor?.immediateLines.join('\n')).not.toContain('hello');
		editor?.dispatchEvent(
			new CustomEvent(VBA_EDITOR_EVENTS.run, { detail: { module: 'Module1', procedure: 'Hello' } }),
		);
		await expect.poll(() => editor?.immediateLines.join('\n')).toContain('hello');
		await session.load(withMacro);
		expect(macroDialog?.model.canRun).toBe(false);
		expect(notices.querySelector('office-ui-vba-trust-bar')).not.toBeNull();
		expect(starts()).toBe(1);
	});

	it('saves edited modules and leaves execution disabled', async () => {
		const bytes = new Uint8Array(readFileSync(fixture));
		const { session, edits, starts } = mount();
		await session.load(bytes);
		session.openEditor();
		const source = 'Public Sub Hello()\r\nDebug.Print "edited"\r\nEnd Sub\r\n';
		document
			.querySelector('office-ui-vba-editor')
			?.dispatchEvent(
				new CustomEvent(VBA_EDITOR_EVENTS.sourceChange, { detail: { module: 'Module1', source } }),
			);
		expect(edits()).toBe(1);
		const updated = await session.save(bytes);
		const read = await readVbaProject(updated.bytes);
		expect(
			read.status === 'ok' &&
				read.project.modules().find((module) => module.name === 'Module1')?.code,
		).toBe(source);
		expect(starts()).toBe(0);
	});
});
