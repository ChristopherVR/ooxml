import { afterEach, describe, expect, it, vi } from 'vitest';
import { buildBasicPackage } from '../../../../core/vba/test-support/basic-package';
import type { OfficeUiVbaBasicPicker } from '../basic-picker';
import { VBA_TRUST_EVENTS, type OfficeUiVbaEditor, type OfficeUiVbaMacrosDialog } from '../index';
import { VbaDocumentSession } from './index';
import type { BasicBytes } from './basic';

const sessions: VbaDocumentSession[] = [];
afterEach(() => {
	for (const session of sessions.splice(0)) session.dispose();
	document.body.replaceChildren();
});

function mount(source: BasicBytes) {
	const start = vi.fn(() => {
		throw new Error('Unexpected execution');
	});
	const notices = document.createElement('div');
	document.body.append(notices);
	const onNotice = vi.fn();
	const session = new VbaDocumentSession({
		product: 'excel',
		appName: 'Calc',
		dialogs: document.body,
		notices,
		fileName: () => 'Book.ods',
		locale: () => 'en',
		readOnly: () => false,
		onChange: () => {
			throw new Error('Unexpected Basic source edit');
		},
		onNotice,
		startWorker: start,
	});
	sessions.push(session);
	session.bindBasic('spreadsheet', source);
	const trust = () => notices.querySelector('office-ui-vba-trust-bar');
	const open = async (command: 'editor' | 'macros') => {
		await session.chooseBasic(command);
		const picker = document.querySelector<OfficeUiVbaBasicPicker>('office-ui-vba-basic-picker')!;
		await picker.updateComplete;
		return picker;
	};
	return { session, start, onNotice, open, trust };
}

const libraries = () =>
	buildBasicPackage('spreadsheet', {
		Standard: { Entry: 'Public Sub Auto_Open()\nEnd Sub' },
		Reports: { Entry: 'Option VBASupport 1\nPublic Sub PrintReport()\nEnd Sub', Broken: null },
	});

describe('Basic document sessions', () => {
	it('leaves all modules unselected on cancel and ignores a detached dialog', async () => {
		const { open, trust, start } = mount(libraries);
		const first = await open('macros');
		expect(first.entries.map((e) => e.library + '.' + e.name)).toEqual([
			'Standard.Entry',
			'Reports.Entry',
			'Reports.Broken',
		]);
		expect(first.selection.size).toBe(0);
		expect(first.shadowRoot!.querySelector<HTMLButtonElement>('button.primary')!.disabled).toBe(
			true,
		);
		first.cancel!();
		const next = await open('macros');
		await first.choose!([first.entries[0]!]);
		expect(next.isConnected).toBe(true);
		expect(next.selection.size).toBe(0);
		expect(trust()).toBeNull();
		expect(start).not.toHaveBeenCalled();
	});

	it('allows a read-only preview without consent, and scopes consent to the exact library', async () => {
		const bytes = await libraries();
		const source = vi.fn(() => bytes);
		const { open, trust, start, session } = mount(source);
		const first = await open('editor');
		bytes.fill(0);
		await first.choose!([first.entries[0]!]);
		const editor = document.querySelector<OfficeUiVbaEditor>('office-ui-vba-editor')!;
		await editor.updateComplete;
		expect(editor.project?.readOnly).toBe(true);
		expect(editor.project?.modules[0]?.source).toContain('Auto_Open');
		expect(session.hasProjectChanges).toBe(false);
		const stale = trust()!;
		stale.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
		expect(trust()).toBeNull();
		expect(session.runAssignedMacro('Auto_Open')).toBe(false);
		const same = await open('macros');
		expect([...same.selection]).toEqual([same.entries[0]]);
		await same.choose!([...same.selection]);
		const list = document.querySelector<OfficeUiVbaMacrosDialog>('office-ui-vba-macros-dialog')!;
		expect(list.model?.canRun).toBe(true);
		expect(list.model?.canEdit).toBe(false);
		expect(list.model?.hasOptions).toBe(false);
		const other = await open('editor');
		await other.choose!([other.entries[1]!]);
		await editor.updateComplete;
		stale.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
		expect(trust()).not.toBeNull();
		expect(list.model?.canRun).toBe(false);
		expect(list.model?.macros.map((m) => m.name)).toEqual(['PrintReport']);
		expect(editor.project?.modules[0]?.source).toContain('PrintReport');
		expect(editor.project?.modules[0]?.source).not.toContain('Auto_Open');
		expect(source).toHaveBeenCalledTimes(1);
		expect(start).not.toHaveBeenCalled();
	});

	it('separates the export selection from the modules enabled for execution', async () => {
		const { session, open, trust, start } = mount(libraries);
		const select = await open('macros');
		await select.choose!([select.entries[0]!]);
		trust()!.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
		const pending = session.chooseBasicCopy();
		const copy = () => document.querySelector<OfficeUiVbaBasicPicker>('office-ui-vba-basic-picker');
		await expect.poll(copy).not.toBeNull();
		expect(copy()!.selection.size).toBe(0);
		copy()!.choose!([select.entries[1]!]);
		const choice = await pending;
		expect(choice && choice.basicModules?.modules).toEqual([select.entries[1]]);
		const again = await open('macros');
		expect([...again.selection]).toEqual([select.entries[0]]);
		expect(trust()).toBeNull();
		expect(start).not.toHaveBeenCalled();
	});

	it('keeps a selection error in the picker without reading unrelated broken modules', async () => {
		const { open, trust, start } = mount(libraries);
		const picker = await open('macros');
		for (const bad of [picker.entries.slice(0, 2), picker.entries.slice(2)]) {
			await picker.choose!(bad);
			expect(picker.unavailable).toBe(true);
			expect(picker.busy).toBe(false);
			expect(trust()).toBeNull();
		}
		await picker.choose!([picker.entries[1]!]);
		expect(trust()).not.toBeNull();
		expect(picker.isConnected).toBe(false);
		expect(start).not.toHaveBeenCalled();
	});

	it('ignores catalog and source reads that outlive their document', async () => {
		let provide!: (bytes: Uint8Array) => void;
		const pending = new Promise<Uint8Array>((resolve) => {
			provide = resolve;
		});
		const first = mount(() => pending);
		const opening = first.session.chooseBasic('macros');
		first.session.dispose();
		provide(await libraries());
		await opening;
		expect(document.querySelector('office-ui-vba-basic-picker')).toBeNull();
		expect(first.onNotice).not.toHaveBeenCalled();
		const next = mount(libraries);
		const picker = await next.open('macros');
		const choosing = picker.choose!([picker.entries[0]!]);
		next.session.dispose();
		await choosing;
		expect(picker.isConnected).toBe(false);
		expect(next.trust()).toBeNull();
		expect(document.querySelector('office-ui-vba-macros-dialog')).toBeNull();
		expect(next.start).not.toHaveBeenCalled();
	});
});
