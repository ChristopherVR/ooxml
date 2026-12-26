// @vitest-environment jsdom
import { createVbaProjectModel } from 'ooxml-core/vba';
import type { LinkedWorkbookFile, LinkedWorkbookRequest } from 'ooxml-core/embedding';
import { createWorkbook, getCell, loadXlsx, saveXlsx, type ExternalLink } from 'ooxml-core/xlsx';
import { afterEach, expect, it, vi } from 'vitest';
import { testVbaWorker } from '../vba/__fixtures__/worker';
import * as sandbox from '../vba/host/index';
// Loaded before the first test, which would else wait for its transform.
import './linked-macros';
import { VBA_TRUST_EVENTS, type OfficeUiVbaTrustBar } from '../vba';
import { shellFixture } from './test-support/shell';

const cleanup: (() => void)[] = [];
afterEach(() => {
	for (const stop of cleanup.splice(0)) stop();
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

type Code = Record<string, string>;

async function bytesOf(code: Code | undefined): Promise<Uint8Array> {
	const book = createWorkbook({ sheets: ['Data'] });
	book.sheets[0]!.codeName = 'Sheet1';
	book.codeName = 'ThisWorkbook';
	if (!code) return saveXlsx(book);
	const project = createVbaProjectModel('excel', {
		documentModules: ['ThisWorkbook', 'Sheet1'],
	});
	for (const [name, source] of Object.entries(code)) {
		const module = project.module(name) ?? project.addModule('standard');
		project.setModuleCode(module.name, source);
	}
	return saveXlsx(book, { vbaProject: project.toBytes() });
}

const linkTo = (target: string): ExternalLink => ({
	part: '',
	kind: 'workbook',
	target,
	sheetNames: [],
	sheets: [],
});

const MARK = `Public Sub Mark()
 Range("A1").Value2 = ThisWorkbook.Name
 Range("B1").Value2 = Range("C1").Value2
End Sub`;
const HANDLER = `Private Sub Worksheet_Change(ByVal Target As Range)
 If Target.Address = "$A$1" Then Range("C1").Value2 = "handled"
End Sub`;

async function mount({
	caller,
	linked = { Module1: MARK },
	targets = ['C:\\Team\\Tools.xlsm'],
	file,
}: {
	caller?: Code;
	linked?: Code | null;
	targets?: string[];
	file?: Partial<LinkedWorkbookFile>;
} = {}) {
	const started = vi
		.spyOn(sandbox, 'createVbaSandboxChannel')
		.mockImplementation(async () => testVbaWorker());
	const workbook = await loadXlsx(await bytesOf(caller));
	workbook.format = caller ? 'xlsm' : 'xlsx';
	workbook.externalLinks = targets.map(linkTo);
	const { core, host } = shellFixture(null);
	cleanup.push(() => core.vba.destroy());
	core.vbaNotices = document.createElement('div');
	host.shadowRoot!.append(core.vbaNotices);
	const toasts: string[] = [];
	core.shell = { render() {}, relocalize() {}, toast: (message) => void toasts.push(message) };
	core.fileName = 'Budget.xlsm';
	core.setWorkbook(workbook);
	const bytes = await bytesOf(linked ?? undefined);
	const resolve = vi.fn(
		async (_request: LinkedWorkbookRequest): Promise<LinkedWorkbookFile | undefined> => ({
			bytes,
			...file,
		}),
	);
	core.setCustomization({ dataSources: { linkedWorkbooks: { resolve } } });
	const run = (link = 1) => core.ctx.linkedMacro?.({ name: 'Mark', kind: 'workbook', link });
	const dialog = () => host.shadowRoot!.querySelector<HTMLElement>('[data-dialog="linked-macro"]');
	const button = (label: string) =>
		[...dialog()!.querySelectorAll('button')].find((each) => each.textContent === label)!;
	const click = async (link = 1) => {
		run(link)!();
		await expect.poll(dialog).not.toBeNull();
	};
	const bars = () => [
		...core.vbaNotices!.querySelectorAll<OfficeUiVbaTrustBar>('office-ui-vba-trust-bar'),
	];
	const bar = (name?: string) => bars().find((each) => each.model.file === name);
	const enable = (name?: string) =>
		bar(name)!.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
	const openLinked = async (link = 1, name = 'Tools.xlsm') => {
		await click(link);
		button('Open').click();
		await expect.poll(() => bar(name)).toBeDefined();
	};
	const value = (column: number) => getCell(core.workbook!.sheets[0]!, 0, column)?.value ?? null;
	const idle = () => expect.poll(() => core.linkedMacros?.busy || core.vba.busy).toBeFalsy();
	return {
		...{ core, host, started, resolve, toasts, bytes, workbook },
		...{ run, dialog, button, click, bar, bars, enable, openLinked, value, idle },
	};
}

it('asks, opens the file once and runs only after its own Enable Content', async () => {
	const t = await mount({
		linked: {
			Module1: MARK,
			ThisWorkbook: `Private Sub Workbook_Open()
 Range("D1").Value2 = "opened"
End Sub`,
		},
	});
	await t.click();
	expect(t.dialog()!.textContent).toContain('Mark');
	expect(t.dialog()!.textContent).toContain('Tools.xlsm');
	expect(t.dialog()!.textContent).toContain('C:\\Team\\Tools.xlsm');
	expect(t.dialog()!.contains(t.host.shadowRoot!.activeElement)).toBe(true);
	expect(t.host.shadowRoot!.activeElement?.textContent).toBe('Cancel');
	expect(t.resolve).not.toHaveBeenCalled();
	t.button('Open').click();
	await expect.poll(() => t.bar('Tools.xlsm')).toBeDefined();
	expect(t.resolve.mock.calls[0]![0]).toMatchObject({
		target: 'C:\\Team\\Tools.xlsm',
		index: 0,
		purpose: 'macro',
	});
	expect(t.started).not.toHaveBeenCalled();
	const message = t.bar('Tools.xlsm')!.shadowRoot!.querySelector('office-ui-message-bar')!;
	await expect.poll(() => message.shadowRoot!.textContent).toContain('Tools.xlsm');
	await expect.poll(() => message.shadowRoot!.activeElement?.textContent).toBe('Enable Content');
	// A later change of the host's buffer changes nothing.
	t.bytes.fill(0);
	t.enable('Tools.xlsm');
	await expect.poll(() => t.value(3)).toBe('opened');
	await t.idle();
	expect(t.value(0)).toBeNull();
	t.run()!();
	await expect.poll(() => t.value(0)).toBe('Tools.xlsm');
	await t.idle();
	expect(t.dialog()).toBeNull();
	expect(t.resolve).toHaveBeenCalledOnce();
	expect(t.core.workbook).toBe(t.workbook);
});

it('runs the handlers of this workbook only when its own macros are enabled', async () => {
	const t = await mount({ caller: { Sheet1: HANDLER } });
	await expect.poll(() => t.bar()).toBeDefined();
	await t.openLinked();
	t.enable('Tools.xlsm');
	t.run()!();
	await expect.poll(() => t.value(0)).toBe('Tools.xlsm');
	await t.idle();
	expect(t.value(2)).toBeNull();
	expect(t.bar()).toBeDefined();
	t.enable();
	t.core.session!.clearRange(0, { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } }, 'contents');
	await t.idle();
	t.run()!();
	// The handler has ended before the next line of the linked macro reads its result.
	await expect.poll(() => t.value(1)).toBe('handled');
});

it('keeps one EnableEvents for both workbooks', async () => {
	const t = await mount({
		caller: { Sheet1: HANDLER },
		linked: {
			Module1: `Public Sub Mark()
 Application.EnableEvents = False
 Range("A1").Value2 = 1
 Range("B1").Value2 = "done"
End Sub`,
		},
	});
	await expect.poll(() => t.bar()).toBeDefined();
	t.enable();
	await t.openLinked();
	t.enable('Tools.xlsm');
	t.run()!();
	await expect.poll(() => t.value(1)).toBe('done');
	await t.idle();
	expect(t.value(2)).toBeNull();
	expect(t.core.vbaApplication.enableEvents).toBe(false);
	t.core.setWorkbook(createWorkbook());
	expect(t.core.vbaApplication.enableEvents).toBe(true);
});

it('refuses its own file name, a second file of the same name and a fifth file', async () => {
	const targets = [
		'D:\\Old\\budget.XLSM',
		...[1, 2, 3, 4, 5].map((n) => `Tools${n}.xlsm`),
		'E:\\Tools1.xlsm',
	];
	const t = await mount({ targets });
	const told = (text: string) => expect.poll(() => t.toasts.at(-1)).toContain(text);
	t.run(1)!();
	await told('budget.XLSM cannot be opened because a workbook with the same name');
	await t.openLinked(2, 'Tools1.xlsm');
	t.run(7)!();
	await told('Tools1.xlsm cannot be opened because a workbook with the same name');
	for (const n of [2, 3, 4]) await t.openLinked(n + 1, `Tools${n}.xlsm`);
	t.run(6)!();
	await told('Only 4 linked workbooks can be open at once.');
	expect(t.resolve).toHaveBeenCalledTimes(4);
	// A link that is gone lets its workbook go.
	t.workbook.externalLinks![1] = linkTo('Elsewhere.xlsm');
	await t.openLinked(6, 'Tools5.xlsm');
	expect(t.bar('Tools1.xlsm')).toBeUndefined();
});

it('says so when the macro cannot run, and keeps asking when the host has no file', async () => {
	const t = await mount({ linked: null });
	await t.click();
	t.resolve.mockResolvedValueOnce(undefined);
	t.button('Open').click();
	await expect.poll(() => t.dialog()!.textContent).toContain('the source could not be found');
	t.button('Open').click();
	await expect
		.poll(() => t.toasts.at(-1))
		.toBe(
			'Cannot run the macro Mark. It may not be available in Tools.xlsm, or macros may be disabled.',
		);
	expect(t.bars()).toEqual([]);
	await t.click();
	t.button('Cancel').click();
	await expect.poll(t.dialog).toBeNull();
	expect(t.resolve).toHaveBeenCalledTimes(2);
	expect(t.started).not.toHaveBeenCalled();
});

it('blocks the macros of a file the host marks as from the internet', async () => {
	const t = await mount({ file: { origin: 'internet' } });
	await t.openLinked();
	expect(t.bar('Tools.xlsm')!.model.kind).toBe('internet');
	t.enable('Tools.xlsm');
	t.run()!();
	await new Promise((resolve) => setTimeout(resolve, 20));
	expect(t.started).not.toHaveBeenCalled();
	expect(t.value(0)).toBeNull();
});

it.each([
	['another workbook is shown', (t) => void t.core.setWorkbook(createWorkbook())],
	['macros are turned off', (t) => void t.host.setAttribute('disable-macros', '')],
	['the workbook is locked', (t) => void t.core.setReadOnly(true)],
	[
		'the host turns linked macros off',
		(t) => void t.core.setCustomization({ activeContent: { linkedMacros: false } }),
	],
	['the editor is removed', (t) => t.core.vba.dispose()],
] satisfies [string, (t: Awaited<ReturnType<typeof mount>>) => void][])(
	'releases the linked workbook when %s',
	async (_name, change) => {
		const t = await mount({
			linked: {
				Module1: `Public Sub Mark()
 MsgBox "Wait"
 Range("A1").Value2 = 1
End Sub`,
			},
		});
		await t.openLinked();
		t.enable('Tools.xlsm');
		t.run()!();
		await expect.poll(() => t.core.linkedMacros?.busy).toBe(true);
		change(t);
		await expect.poll(() => t.core.linkedMacros?.busy).toBeFalsy();
		expect(t.bars()).toEqual([]);
		await new Promise((resolve) => setTimeout(resolve, 20));
		expect(getCell(t.workbook.sheets[0]!, 0, 0)?.value ?? null).toBeNull();
	},
);

it('drops a file that arrives after another workbook was shown', async () => {
	const t = await mount();
	let answer!: (file: LinkedWorkbookFile) => void;
	t.resolve.mockImplementationOnce(() => new Promise((resolve) => (answer = resolve)));
	await t.click();
	t.button('Open').click();
	await expect.poll(() => t.resolve.mock.calls.length).toBe(1);
	t.core.setWorkbook(createWorkbook());
	answer({ bytes: t.bytes });
	await new Promise((resolve) => setTimeout(resolve, 20));
	expect(t.bars()).toEqual([]);
	expect(t.core.linkedMacros).toBeUndefined();
});

it('stays inert where macros or linked macros may not run', async () => {
	const t = await mount();
	expect(t.run()).toBeDefined();
	expect(t.run(2)).toBeUndefined();
	t.core.setReadOnly(true);
	expect(t.run()).toBeUndefined();
	t.core.setReadOnly(false);
	t.host.setAttribute('disable-macros', '');
	expect(t.run()).toBeUndefined();
	t.host.removeAttribute('disable-macros');
	for (const activeContent of [{ linkedMacros: false }, { fileOrigin: 'internet' }] as const) {
		t.core.setCustomization({ activeContent });
		expect(t.run()).toBeUndefined();
	}
	t.core.setCustomization(null);
	expect(t.run()).toBeDefined();
});

const OFF = (t: Awaited<ReturnType<typeof mount>>) => ({
	...t.core.customizationInput,
	activeContent: { linkedMacros: false },
});

it.each([
	['the host turns linked macros off', (t) => void t.core.setCustomization(OFF(t))],
	['the workbook is locked', (t) => void t.core.setReadOnly(true)],
	['another workbook is shown', (t) => void t.core.setWorkbook(createWorkbook())],
	['its link is gone', (t) => void (t.workbook.externalLinks = [])],
] satisfies [string, (t: Awaited<ReturnType<typeof mount>>) => void][])(
	'asks the host for nothing when %s while the question is open',
	async (_name, change) => {
		const t = await mount();
		await t.click();
		const open = t.button('Open');
		change(t);
		open.click();
		await new Promise((resolve) => setTimeout(resolve, 20));
		expect(t.resolve).not.toHaveBeenCalled();
		expect(t.dialog()).toBeNull();
	},
);

it('tells the host to stop looking when linked macros are turned off', async () => {
	const t = await mount();
	t.resolve.mockImplementationOnce(() => new Promise(() => undefined));
	await t.click();
	t.button('Open').click();
	await expect.poll(() => t.resolve.mock.calls.length).toBe(1);
	t.core.setCustomization(OFF(t));
	await expect.poll(() => t.resolve.mock.calls[0]![0].signal?.aborted).toBe(true);
	expect(t.dialog()).toBeNull();
});

it('does not take the second click of a double click as the answer', async () => {
	const t = await mount();
	await t.click();
	const click = (detail: number) =>
		t.button('Open').dispatchEvent(new MouseEvent('click', { detail, bubbles: true }));
	click(2);
	expect(t.resolve).not.toHaveBeenCalled();
	click(1);
	await expect.poll(() => t.resolve.mock.calls.length).toBe(1);
});

it('stops at once while a room is being joined, before anything else is written', async () => {
	const t = await mount({
		linked: {
			Module1: `Public Sub Mark()
 MsgBox "Wait"
 Range("A1").Value2 = 1
End Sub`,
		},
	});
	await t.openLinked();
	t.enable('Tools.xlsm');
	t.run()!();
	const ok = () =>
		t.host.shadowRoot!.querySelector('office-ui-vba-msgbox')?.shadowRoot?.querySelector('button');
	await expect.poll(ok).toBeTruthy();
	// Joining takes a while and tells the editor only when it is done.
	vi.spyOn(t.core.collab, 'busy', 'get').mockReturnValue(true);
	ok()!.click();
	await expect.poll(() => t.core.linkedMacros?.busy).toBeFalsy();
	expect(t.value(0)).toBeNull();
});

it('does not start the open macros of a linked file while a room is being joined', async () => {
	const t = await mount({
		linked: {
			Module1: MARK,
			ThisWorkbook: `Private Sub Workbook_Open()
 Debug.Print "opened"
End Sub`,
		},
	});
	await t.openLinked();
	vi.spyOn(t.core.collab, 'busy', 'get').mockReturnValue(true);
	t.enable('Tools.xlsm');
	await new Promise((resolve) => setTimeout(resolve, 20));
	expect(t.started).not.toHaveBeenCalled();
});

it('turns events on again when a linked macro was cut off or its workbook let go', async () => {
	const linked = {
		Module1: `Public Sub Mark()
 Application.EnableEvents = False
 MsgBox "Wait"
End Sub`,
	};
	const waiting = async () => {
		const t = await mount({ linked });
		await t.openLinked();
		t.enable('Tools.xlsm');
		t.run()!();
		await expect.poll(() => t.core.vbaApplication.enableEvents).toBe(false);
		return t;
	};
	const cut = await waiting();
	cut.core.setCustomization(OFF(cut));
	await expect.poll(() => cut.core.vbaApplication.enableEvents).toBe(true);
	const removed = await waiting();
	removed.core.vba.dispose();
	expect(removed.core.vbaApplication.enableEvents).toBe(true);
});

it('leaves single undoable edits when a linked macro fails half-way', async () => {
	const t = await mount({
		linked: {
			Module1: `Public Sub Mark()
 Range("A1").Value2 = 1
 Range("B1").Value2 = 2
 Err.Raise 5
End Sub`,
		},
	});
	await t.openLinked();
	t.enable('Tools.xlsm');
	t.run()!();
	await expect.poll(() => t.value(1)).toBe(2);
	const session = t.core.session!;
	session.undo();
	expect([t.value(0), t.value(1)]).toEqual([1, null]);
	session.undo();
	expect([t.value(0), session.canUndo()]).toEqual([null, false]);
});

it('does not let a linked macro write to a protected sheet', async () => {
	const t = await mount({
		linked: {
			Module1: `Public Sub Mark()
 On Error Resume Next
 Range("A1").Value2 = 1
 MsgBox CStr(Err.Number)
End Sub`,
		},
	});
	t.workbook.sheets[0]!.protection = { sheet: true };
	await t.openLinked();
	t.enable('Tools.xlsm');
	t.run()!();
	const box = () => t.host.shadowRoot!.querySelector('office-ui-vba-msgbox')?.shadowRoot;
	await expect.poll(() => box()?.textContent).toContain('1004');
	expect(t.value(0)).toBeNull();
});

it('asks for the password of an encrypted linked workbook and keeps to the limits', async () => {
	const { encryptOoxmlPackage } = await import('ooxml-core/crypto');
	const t = await mount();
	t.resolve.mockResolvedValue({ bytes: new Uint8Array(await encryptOoxmlPackage(t.bytes, 'pw')) });
	await t.click();
	t.button('Open').click();
	const asks = () => t.host.shadowRoot!.querySelector<HTMLElement>('[data-dialog="open-password"]');
	await expect.poll(asks).not.toBeNull();
	const answer = (text: string) => {
		asks()!.querySelector('input')!.value = text;
		asks()!.querySelector<HTMLButtonElement>('.xve-btn-primary')!.click();
	};
	const first = asks();
	answer('wrong');
	await expect.poll(() => asks() !== first && asks()).toBeTruthy();
	answer('pw');
	await expect.poll(() => t.bar('Tools.xlsm')).toBeDefined();
	expect(t.started).not.toHaveBeenCalled();
});

it('opens no linked workbook past the limits of the editor', async () => {
	const t = await mount();
	t.core.limits = { maxTotalBytes: 1000 };
	await t.click();
	t.button('Open').click();
	await expect.poll(() => t.toasts.length).toBe(1);
	expect(t.bars()).toEqual([]);
});
