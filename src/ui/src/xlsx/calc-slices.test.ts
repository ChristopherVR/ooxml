// @vitest-environment jsdom
// A recalculation that outlasts the edit that started it: the page gets control back, the status
// bar shows how far it is, and everything ends as if it had run at once.
import { createWorkbook, getCell, parseRange, putCell, type Workbook } from 'ooxml-core/xlsx';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { allCommands } from './commands/index';
import { runFileCommand } from './editor-files';
import { openFilterMenu } from './grid/filter-menu';
import { GridView } from './grid/grid-view';
import { mountSheetTabs } from './sheet-tabs/index';
import { createStatusBar } from './status-bar';
import { flush, shellFixture } from './test-support/shell';

const ROWS = 60;

/** A1 and a chain down column B that reads it. */
function chain(): Workbook {
	const wb = createWorkbook();
	const sheet = wb.sheets[0]!;
	putCell(sheet, 0, 0, { value: 1 });
	for (let r = 0; r < ROWS; r++)
		putCell(sheet, r, 1, { formula: r ? `B${r}+1` : 'A1', value: 1 + r });
	return wb;
}

/** Milliseconds each look at the clock takes: large ones stand for slow formulas. */
let step = 0;
let clock = 0;
beforeEach(() => {
	step = clock = 0;
	vi.spyOn(performance, 'now').mockImplementation(() => (clock += step));
});
afterEach(() => {
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

function open() {
	const fx = shellFixture(chain());
	const { core } = fx;
	core.commands.registerAll(allCommands());
	core.session!.calculateNow({ full: true });
	core.dirty.set(false);
	const repaints: unknown[] = [];
	core.ctx.onModelChange((change) => repaints.push((change as { kind?: string }).kind));
	const last = () => getCell(core.workbook!.sheets[0]!, ROWS - 1, 1)?.value;
	const type = (text: string) =>
		core.session!.calculation!.interactively(() => core.session!.setCellInput(0, 0, 0, text));
	const settled = () =>
		vi.waitFor(() => expect(core.session!.calculation!.progress()).toBeUndefined());
	const announced = () => fx.events.filter((event) => event.type === 'workbook-change').length;
	return { ...fx, core, repaints, last, type, settled, announced };
}

it('never pauses or shows a quick recalculation', () => {
	const { core, last, type } = open();
	type('5');
	expect(last()).toBe(ROWS + 4);
	expect(core.calcSlices.percent).toBeUndefined();
});

it('gives the page back, repaints meanwhile and settles', async () => {
	const { core, last, type, settled, repaints, announced } = open();
	step = 20;
	const before = announced();
	type('5');
	expect(last()).toBe(ROWS);
	const { revision } = core;
	const seen = new Set<number | undefined>();
	core.ctx.onModelChange(() => seen.add(core.calcSlices.percent));
	await settled();
	expect(last()).toBe(ROWS + 4);
	expect(repaints.filter((kind) => kind === 'calculation').length).toBeGreaterThan(2);
	const percents = [...seen].filter((value) => value !== undefined);
	expect(percents.length).toBeGreaterThan(1);
	expect(percents).toEqual([...percents].sort((a, b) => a - b));
	expect(core.calcSlices.percent).toBeUndefined();
	// The host hears that values changed, but it is no further edit.
	expect(announced()).toBe(before + 2);
	expect(core.revision).toBe(revision);
});

it('keeps the settling out of the unsaved changes', async () => {
	const { core, type, settled } = open();
	step = 20;
	type('5');
	core.dirty.set(false);
	await settled();
	expect(core.dirty.dirty).toBe(false);
});

it('runs commands that need no results at once, and finishes for the others', async () => {
	const { core, last, type } = open();
	const { calculation } = core.session!;
	step = 20;
	type('5');
	await core.commands.run('home.bold');
	expect(calculation!.progress()).toBeDefined();
	await core.commands.run('edit.undo');
	expect(calculation!.progress()).toBeDefined();
	await core.commands.run('data.sort-asc');
	expect(calculation!.progress()).toBeUndefined();
	expect(last()).toBe(ROWS + 4);
});

it('prints final values from File > Print, which runs no command', async () => {
	const { core, type } = open();
	step = 20;
	type('5');
	expect(core.session!.calculation!.progress()).toBeDefined();
	await runFileCommand(core, 'print', undefined);
	const printed = document.querySelector('iframe')!.contentDocument!.querySelectorAll('td');
	expect([...printed].map((cell) => cell.textContent)).toContain(String(ROWS + 4));
});

it('lists final values in a filter menu', () => {
	const { core, type } = open();
	core.session!.setAutoFilter(0, parseRange('B57:B60')!);
	const container = document.createElement('div');
	document.body.append(container);
	const view = new GridView(core.ctx, container);
	step = 20;
	type('50');
	const at = { x: 0, y: 0, w: 80, h: 20 };
	openFilterMenu(
		view,
		1,
		at,
		() => undefined,
		() => undefined,
	);
	const listed = view.view.querySelectorAll('.xg-fm-list label');
	expect([...listed].map((label) => label.textContent)).toEqual(['107', '108', '109']);
});

it('renames a sheet without waiting for the results, and leaves the tabs alone meanwhile', () => {
	const { core, type } = open();
	const strip = document.createElement('div');
	document.body.append(strip);
	const unmount = mountSheetTabs(core.ctx, strip);
	step = 20;
	type('5');
	const tab = strip.querySelector<HTMLElement>('.xst-tab')!;
	tab.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
	const input = strip.querySelector<HTMLInputElement>('.xst-rename')!;
	input.value = 'Renamed';
	input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }));
	expect(core.workbook!.sheets[0]!.name).toBe('Renamed');
	expect(core.session!.calculation!.progress()).toBeDefined();
	// Nothing on a tab depends on a result; rendering would scroll the strip back.
	tab.title = 'kept';
	core.notifyModel({ kind: 'calculation' });
	expect(tab.title).toBe('kept');
	unmount();
});

it('stops with the workbook', async () => {
	const { core, type } = open();
	step = 20;
	type('5');
	core.setWorkbook(createWorkbook());
	expect(core.calcSlices.percent).toBeUndefined();
	await new Promise((resolve) => setTimeout(resolve, 20));
	expect(getCell(core.workbook!.sheets[0]!, 0, 0)).toBeUndefined();
});

it('shows and says the progress in the status bar', async () => {
	const { core } = open();
	let percent: number | undefined;
	const bar = createStatusBar(core.ctx, {
		showNotes: () => undefined,
		setZoom: () => undefined,
		calculated: () => percent,
	});
	document.body.append(bar.element);
	const text = async (id: string) => {
		bar.refresh();
		await (bar.element as HTMLElement & { updateComplete?: Promise<unknown> }).updateComplete;
		return bar.element.shadowRoot!.querySelector(`[data-item="${id}"]`)?.textContent;
	};
	expect(await text('calculating')).toBeUndefined();
	expect(await text('calculation-status')).toBe('');
	percent = 40;
	expect(await text('calculating')).toBe('Calculating: 40%');
	expect(await text('calculation-status')).toBe('Calculating');
	const live = bar.element.shadowRoot!.querySelector('[data-item="calculation-status"]')!;
	expect(live.getAttribute('aria-live')).toBe('polite');
	percent = 80;
	expect(await text('calculation-status')).toBe('Calculating');
	percent = undefined;
	expect(await text('calculating')).toBeUndefined();
	expect(await text('calculation-status')).toBe('Calculation finished');
	await flush();
});
