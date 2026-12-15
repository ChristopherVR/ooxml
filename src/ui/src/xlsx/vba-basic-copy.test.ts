// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import type { DocumentSaveMeta } from 'ooxml-core/embedding';
import { listOpenDocumentBasicModules, inspectBasicVbaProject } from 'ooxml-core/vba/run';
import { createWorkbook } from 'ooxml-core/xlsx';
import { loadWorkbook } from 'ooxml-core/xlsx/load';
import { buildBasicWorkbook } from '../../../core/vba/test-support/basic-package';
import type { OfficeUiVbaBasicPicker } from '../vba/basic-picker';
import { isSaving, loadInto, runFileCommand, saveBytes } from './editor-files';
import { shellFixture } from './test-support/shell';

const cleanup: (() => void)[] = [];
afterEach(() => {
	for (const stop of cleanup.splice(0)) stop();
	document.body.replaceChildren();
});

async function mount() {
	const { core, host } = shellFixture(null);
	cleanup.push(() => core.vba.destroy());
	core.vbaNotices = document.createElement('div');
	host.shadowRoot!.append(core.vbaNotices);
	const source = await buildBasicWorkbook();
	await loadInto(core, source, 'Budget.ods');
	expect(core.workbook?.format).toBe('ods');
	expect(core.workbook?.hasBasicCatalog).toBe(true);
	expect(core.vba.enabled).toBe(true);
	source.fill(0);
	const save = vi.fn(async (_bytes: Uint8Array, _meta: DocumentSaveMeta) => undefined);
	core.storage = { save };
	core.dirty.set(true);
	const picker = () =>
		host.shadowRoot!.querySelector<OfficeUiVbaBasicPicker>('office-ui-vba-basic-picker');
	const show = async () => {
		const pending = runFileCommand(core, 'saveAs', 'Budget.ods');
		await expect.poll(picker, { timeout: 5000 }).not.toBeNull();
		const target = picker()!;
		await target.updateComplete;
		const action = target.shadowRoot!.querySelector<HTMLButtonElement>('button.primary')!;
		const boxes = target.shadowRoot!.querySelectorAll<HTMLInputElement>('input');
		return { pending, target, action, boxes };
	};
	return { core, host, picker, show, save };
}

it('copies only selected original modules without enabling them and resets the next selection', async () => {
	const { core, host, show, save } = await mount();
	const before = core.workbook;
	const { pending, action, boxes, target } = await show();
	expect(boxes).toHaveLength(2);
	expect([...boxes].every((b) => !b.checked)).toBe(true);
	expect(action.textContent).toBe('Save without macros');
	boxes[1]!.click();
	await target.updateComplete;
	expect(action.textContent).toBe('Save with selected macros');
	action.click();
	await pending;
	expect(save).toHaveBeenCalledOnce();
	const [output, meta] = save.mock.calls[0]!;
	expect(meta).toMatchObject({
		reason: 'saveAs',
		keepOriginal: true,
		fileName: 'Copy of Budget.ods',
	});
	const names = await listOpenDocumentBasicModules(output, 'spreadsheet');
	expect(names).toEqual([{ library: 'Reports', name: 'Helpers' }]);
	expect((await inspectBasicVbaProject(output, 'spreadsheet', names)).modules()[0]?.code).toContain(
		'WriteFromVba',
	);
	expect(host.shadowRoot!.querySelector('office-ui-vba-trust-bar')).toBeNull();
	expect(core.workbook).toBe(before);
	expect(core.fileName).toBe('Budget.ods');
	expect(core.dirty.dirty).toBe(true);
	const second = await show();
	expect(second.target.selection.size).toBe(0);
	second.action.click();
	await second.pending;
	expect((await loadWorkbook(save.mock.calls[1]![0])).hasBasicCatalog).toBeUndefined();
	expect((await loadWorkbook(await saveBytes(core, 'ods'))).hasBasicCatalog).toBeUndefined();
});

it('cancels on dismissal and document replacement, and ignores a stale approval', async () => {
	const { core, picker, show, save } = await mount();
	const first = await show();
	first.target.cancel!();
	await first.pending;
	expect(isSaving(core)).toBe(false);
	const next = await show();
	first.target.choose!(first.target.entries);
	expect(picker()).toBe(next.target);
	await runFileCommand(core, 'saveAs', 'Ignored.ods');
	core.setWorkbook(createWorkbook());
	await next.pending;
	next.target.choose!(next.target.entries);
	expect(save).not.toHaveBeenCalled();
	expect(picker()).toBeNull();
	expect(isSaving(core)).toBe(false);
});

it('leaves ordinary Save script-free even after a previous copy included macros', async () => {
	const { core, picker, show, save, host } = await mount();
	const { target, pending } = await show();
	target.choose!(target.entries);
	await pending;
	const ordinary = runFileCommand(core, 'save', undefined);
	const confirm = () => host.shadowRoot!.querySelector('office-ui-message-dialog');
	await expect.poll(confirm).not.toBeNull();
	expect(picker()).toBeNull();
	confirm()!.shadowRoot!.querySelector<HTMLButtonElement>('button.confirm')!.click();
	await ordinary;
	expect(save).toHaveBeenCalledTimes(2);
	expect(save.mock.calls[1]![1]).toMatchObject({
		fileName: 'Copy of Budget.ods',
		keepOriginal: true,
	});
	expect((await loadWorkbook(save.mock.calls[1]![0])).hasBasicCatalog).toBeUndefined();
	expect(core.fileName).toBe('Budget.ods');
	expect(core.dirty.dirty).toBe(true);
});

it('dismisses the export if macros are disabled and falls back to the ordinary copy prompt', async () => {
	const { core, picker, show, save, host } = await mount();
	const { target, pending } = await show();
	host.setAttribute('disable-macros', '');
	await pending;
	target.choose!(target.entries);
	expect(save).not.toHaveBeenCalled();
	const disabled = runFileCommand(core, 'saveAs', 'Copy.ods');
	const confirm = () => host.shadowRoot!.querySelector('office-ui-message-dialog');
	await expect.poll(confirm).not.toBeNull();
	expect(picker()).toBeNull();
	confirm()!.shadowRoot!.querySelector<HTMLButtonElement>('button.confirm')!.click();
	await disabled;
	expect(save).toHaveBeenCalledOnce();
	const [bytes, meta] = save.mock.calls[0]!;
	expect(meta).toMatchObject({ keepOriginal: true, fileName: 'Copy.ods' });
	expect((await loadWorkbook(bytes)).hasBasicCatalog).toBeUndefined();
});
