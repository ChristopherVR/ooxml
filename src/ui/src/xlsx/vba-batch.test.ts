// @vitest-environment jsdom
import { MessageChannel } from 'node:worker_threads';
import { createVbaProjectModel, readVbaProjectBin } from 'ooxml-core/vba';
import { startVbaWorker, type VbaWorkerEndpoint } from 'ooxml-core/vba/worker';
import { VBA_TRUST_EVENTS, type OfficeUiVbaEditor } from '../vba';
import { VbaDocumentSession } from '../vba/session';
import { workbookVbaHost } from './vba-host';
import { expect, it, vi } from 'vitest';
import { createWorkbook, parseRange, getCell } from 'ooxml-core/xlsx';
import { EditorCore } from './editor-core';
import { GridView } from './grid/grid-view';
import { CellEditor } from './grid/cell-editor';
import { gridCommands } from './grid/grid-commands';
import { createGridClipboard } from './clipboard';

it('routes Ctrl+Enter and multi-selection Delete once each to the existing VBA consent gate', () => {
	const host = document.createElement('div');
	host.setAttribute('disable-macros', '');
	document.body.append(host);
	const core = new EditorCore(host);
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	core.setWorkbook(workbook);
	const view = new GridView(core.ctx, host);
	const editor = new CellEditor(view, () => {});
	const clipboard = createGridClipboard({
		ctx: core.ctx,
		sink: editor.field.input,
		isEditing: () => editor.editing,
		setMarquee: () => {},
		selectRange: () => {},
	});
	const commands = gridCommands({
		clipboard,
		isEditing: () => editor.editing,
		cancelEdit: () => editor.cancel(),
		selectAll: () => {},
		openValidationList: () => false,
	});
	const event = vi.spyOn(core.vba, 'worksheetEvent');
	try {
		const ranges = [parseRange('A1:B2')!, parseRange('E4')!];
		core.selection.set({ ranges });
		event.mockClear();
		expect(editor.begin({ mode: 'enter', text: 'test' })).toBe(true);
		expect(editor.commit('none', true)).toBe(true);
		expect(getCell(sheet, 3, 4)?.value).toBe('test');
		expect(event).toHaveBeenCalledExactlyOnceWith({ kind: 'Change', sheet, areas: ranges });
		event.mockClear();
		commands.find((c) => c.id === 'edit.delete')!.run(core.ctx);
		expect(getCell(sheet, 3, 4)?.value ?? null).toBeNull();
		expect(event).toHaveBeenCalledExactlyOnceWith({ kind: 'Change', sheet, areas: ranges });
		event.mockClear();
		const session = core.session!;
		session.batch('Formatting', () => session.clearRange(0, ranges[0]!, 'formats'));
		expect(() =>
			session.batch('Rollback', () => {
				session.setCellInput(0, 1, 0, 'discard');
				throw new Error('abort');
			}),
		).toThrow('abort');
		expect(event).not.toHaveBeenCalled();
		expect(core.vba.enabled).toBe(false);
	} finally {
		event.mockRestore();
		clipboard.destroy();
		editor.destroy();
		view.destroy();
		core.setWorkbook(undefined);
		core.vba.destroy();
		host.remove();
	}
});

it('fires one Worksheet_Change per batch and does not echo a VBA multi-area write', async () => {
	const project = createVbaProjectModel('excel');
	project.setModuleCode(
		'Sheet1',
		'Private Sub Worksheet_Change(ByVal Target As Range)\n' +
			'Debug.Print Target.Address\n' +
			'If Target.Row = 1 Then Range("G5,H7").Value = "macro"\n' +
			'End Sub',
	);
	const read = readVbaProjectBin(project.toBytes(), { host: 'excel' });
	if (read.status !== 'ok') throw new Error(read.status);
	const host = document.createElement('div');
	const notices = document.createElement('div');
	document.body.append(host, notices);
	const core = new EditorCore(host);
	const book = createWorkbook({ sheets: ['Sheet1'] });
	book.sheets[0]!.codeName = 'Sheet1';
	core.setWorkbook(book);
	let starts = 0;
	const session = new VbaDocumentSession({
		product: 'excel',
		appName: 'Microsoft Excel',
		dialogs: document.body,
		notices,
		fileName: () => 'Changes.xlsm',
		locale: () => 'en',
		readOnly: () => false,
		officeHost: (signal) => workbookVbaHost(core, signal),
		onChange: () => {},
		onNotice: () => {},
		startWorker: () => {
			starts++;
			const { port1, port2 } = new MessageChannel();
			startVbaWorker(port2 as unknown as VbaWorkerEndpoint);
			return {
				postMessage: (message) => port1.postMessage(message),
				onMessage(listener) {
					port1.on('message', listener);
					return () => {
						port1.off('message', listener);
					};
				},
				terminate() {
					port1.close();
					port2.close();
				},
			};
		},
	});
	const relay = vi
		.spyOn(core.vba, 'worksheetEvent')
		.mockImplementation((action) => session.worksheetEvent(action));
	try {
		await session.loadResult(async () => read);
		session.openEditor();
		const editor = document.querySelector<OfficeUiVbaEditor>('office-ui-vba-editor')!;
		const edit = core.session!;
		const input = () =>
			edit.batch('Typing', () => {
				edit.setCellInput(0, 0, 0, 'a');
				edit.setCellInput(0, 0, 1, 'b');
			});
		input();
		expect(starts).toBe(0);
		notices
			.querySelector('office-ui-vba-trust-bar')!
			.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
		input();
		edit.batch('Clear Contents', () => {
			edit.clearRange(0, parseRange('A3')!, 'contents');
			edit.clearRange(0, parseRange('C4')!, 'contents');
		});
		const lines = () =>
			editor.immediateLines
				.join('\n')
				.split(/\s*\r?\n\s*/)
				.filter(Boolean);
		await expect.poll(lines).toContain('$A$3,$C$4');
		// A final ordinary edit drains any pending echo of the macro write.
		edit.setCellValue(0, 9, 0, 'done');
		await expect.poll(lines).toContain('$A$10');
		expect(lines()).toEqual(['$A$1:$B$1', '$G$5,$H$7', '$A$3,$C$4', '$A$10']);
		expect(getCell(book.sheets[0]!, 6, 7)?.value).toBe('macro');
		expect(starts).toBe(1);
	} finally {
		relay.mockRestore();
		session.dispose();
		core.setWorkbook(undefined);
		core.vba.destroy();
		document.body.replaceChildren();
	}
});
