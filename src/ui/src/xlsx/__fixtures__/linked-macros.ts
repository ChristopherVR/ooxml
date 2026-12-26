// An editor with a workbook that links to another one with macros.
import { createVbaProjectModel } from 'ooxml-core/vba';
import type { LinkedWorkbookFile, LinkedWorkbookRequest } from 'ooxml-core/embedding';
import { createWorkbook, getCell, loadXlsx, saveXlsx, type ExternalLink } from 'ooxml-core/xlsx';
import { expect, vi } from 'vitest';
import { testVbaWorker } from '../../vba/__fixtures__/worker';
import * as sandbox from '../../vba/host/index';
// Loaded before the first test, which would else wait for its transform.
import '../linked-macros';
import { VBA_TRUST_EVENTS, type OfficeUiVbaTrustBar } from '../../vba';
import { shellFixture } from '../test-support/shell';

const cleanup: (() => void)[] = [];
/** For `afterEach` of the tests that call `mountLinked`. */
export function releaseLinked(): void {
	for (const stop of cleanup.splice(0)) stop();
	document.body.replaceChildren();
	vi.restoreAllMocks();
}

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

export const linkTo = (target: string): ExternalLink => ({
	part: '',
	kind: 'workbook',
	target,
	sheetNames: [],
	sheets: [],
});

export const MARK = `Public Sub Mark()
 Range("A1").Value2 = ThisWorkbook.Name
 Range("B1").Value2 = Range("C1").Value2
End Sub`;
export const HANDLER = `Private Sub Worksheet_Change(ByVal Target As Range)
 If Target.Address = "$A$1" Then Range("C1").Value2 = "handled"
End Sub`;

export async function mountLinked({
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
	/** The OK button of the message box a macro waits for. */
	const ok = () =>
		host.shadowRoot!.querySelector('office-ui-vba-msgbox')?.shadowRoot?.querySelector('button');
	const idle = () => expect.poll(() => core.linkedMacros?.busy || core.vba.busy).toBeFalsy();
	return {
		...{ core, host, started, resolve, toasts, bytes, workbook },
		...{ run, dialog, button, click, bar, bars, enable, openLinked, value, ok, idle },
	};
}

export type LinkedFixture = Awaited<ReturnType<typeof mountLinked>>;
