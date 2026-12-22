import { readVbaProjectBin } from 'ooxml-core/vba';
import { excelVbaHost, type VbaWorksheetPort } from 'ooxml-core/vba/run';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { formProject } from '../../../../core/vba/test-support/form-workbook';
import { testVbaWorker } from '../__fixtures__/worker';
import { VBA_TRUST_EVENTS } from '../index';
import { VbaDocumentSession } from './index';

const loadVbaUserForm = vi.hoisted(() => vi.fn<(registry?: unknown) => Promise<void>>());
vi.mock('../user-form-loader', () => ({ loadVbaUserForm }));

const sessions: VbaDocumentSession[] = [];
beforeEach(() => {
	loadVbaUserForm.mockReset().mockRejectedValue(new TypeError('Failed to fetch chunk'));
});
afterEach(() => {
	for (const session of sessions.splice(0)) session.dispose();
	document.body.replaceChildren();
});

async function open(
	options: Parameters<typeof formProject>[0],
	extra: Partial<ConstructorParameters<typeof VbaDocumentSession>[0]> = {},
	sheetCode?: string,
) {
	const notices = document.createElement('div');
	document.body.append(notices);
	const onNotice = vi.fn();
	const session = new VbaDocumentSession({
		product: 'excel',
		appName: 'Microsoft Excel',
		dialogs: document.body,
		notices,
		fileName: () => 'Book.xlsm',
		locale: () => 'en',
		readOnly: () => false,
		onChange: () => undefined,
		onNotice,
		startWorker: testVbaWorker,
		...extra,
	});
	sessions.push(session);
	const read = readVbaProjectBin(formProject(options), { host: 'excel' });
	if (read.status !== 'ok') throw new Error('Expected a project');
	if (sheetCode) read.project.setModuleCode('Sheet1', sheetCode);
	await session.loadResult(async () => read);
	notices
		.querySelector('office-ui-vba-trust-bar')!
		.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
	return { session, onNotice };
}

it('runs other macros, and says why forms are missing, when the form element cannot load', async () => {
	const { session, onNotice } = await open({
		code: '',
		main: 'Sub Hello()\r\nMsgBox "hi"\r\nEnd Sub\r\n',
	});
	expect(session.runAssignedMacro('Hello')).toBe(true);
	await expect.poll(() => document.querySelector('office-ui-vba-msgbox')).not.toBeNull();
	expect(onNotice).toHaveBeenCalledExactlyOnceWith(
		'Forms could not be loaded, so macros run without them. Reload the page to try again.',
	);
	expect(loadVbaUserForm).toHaveBeenCalledWith(window.customElements);
});

it('keeps the events queued while the form element failed to load', async () => {
	let fail!: (error: Error) => void;
	loadVbaUserForm.mockReturnValue(new Promise((_, reject) => (fail = reject)));
	const written: unknown[] = [];
	const sheet: VbaWorksheetPort = {
		name: 'Sales',
		codeName: 'Sheet1',
		read: () => null,
		write: (_range, values) => void written.push(values),
	};
	const host = excelVbaHost({
		name: () => 'Book.xlsm',
		readOnly: () => false,
		activeSheet: () => 0,
		sheets: () => [sheet],
	});
	const { session } = await open(
		{ code: '', main: 'Sub Hello()\r\nEnd Sub\r\n' },
		{ officeHost: () => host },
		'Private Sub Worksheet_Change(ByVal Target As Range)\r\nRange("B2").Value2 = Target.Address\r\nEnd Sub\r\n',
	);
	expect(session.runAssignedMacro('Hello')).toBe(true);
	await expect.poll(() => loadVbaUserForm.mock.calls.length).toBe(1);
	const origin = { row: 0, col: 0 };
	session.worksheetEvent({ kind: 'Change', sheet, areas: [{ start: origin, end: origin }] });
	fail(new TypeError('Failed to fetch chunk'));
	await expect.poll(() => JSON.stringify(written)).toContain('$A$1');
});

it('does not load the form element for a form that cannot run', async () => {
	const { session, onNotice } = await open({
		// No design the reader understands.
		streams: { f: '00', o: '00' },
		code: '',
		main: 'Sub Hello()\r\nMsgBox "hi"\r\nEnd Sub\r\n',
	});
	expect(session.runAssignedMacro('Hello')).toBe(true);
	await expect.poll(() => document.querySelector('office-ui-vba-msgbox')).not.toBeNull();
	expect(onNotice).not.toHaveBeenCalled();
	expect(loadVbaUserForm).not.toHaveBeenCalled();
});
