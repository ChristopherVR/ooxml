// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook, getCell, putCell } from 'ooxml-core/xlsx';
import { setViewMode } from '../commands/view';
import { defineXlsxEditor, type XlsxEditorElement } from '../component';
import { linkScrolling } from './scroll-link';
import type { WorkbookWindows } from './controller';

const mounted: HTMLElement[] = [];
afterEach(() => {
	for (const element of mounted.splice(0)) element.remove();
});

function mount() {
	defineXlsxEditor();
	const element = document.createElement('xlsx-editor') as XlsxEditorElement;
	mounted.push(element);
	document.body.append(element);
	const book = createWorkbook({ sheets: ['One', 'Two'] });
	putCell(book.sheets[0]!, 0, 0, { value: 'shared' });
	element.workbook = book;
	const core = (element as unknown as { core: import('../editor-core').EditorCore }).core;
	return { element, book, core, run: (id: string) => core.commands.run(id) };
}

describe('View > Window', () => {
	it('has one window until New Window opens another', async () => {
		const { core, run, element } = mount();
		for (const id of ['arrange-all', 'hide-window', 'unhide-window', 'side-by-side'])
			expect(core.commands.isEnabled(`view.${id}`)).toBe(false);
		await run('view.new-window');
		const windows = core.windows as WorkbookWindows;
		expect(windows.list).toHaveLength(2);
		expect(windows.title(windows.active)).toBe('Book1.xlsx:2');
		expect(core.commands.isEnabled('view.arrange-all')).toBe(true);
		expect(element.shadowRoot!.querySelectorAll('.xve-window')).toHaveLength(1);
	});

	it('gives each window its own sheet, selection and panes over the same cells', async () => {
		const { core, run, book } = mount();
		await run('view.new-window');
		const windows = core.windows!;
		core.setActiveSheet(1);
		core.selection.set({ active: { row: 4, col: 2 } });
		await run('view.freeze-top-row');
		expect(book.activeSheet).toBe(0);
		expect(book.sheets[1]!.view.freeze).toBeUndefined();
		expect(core.session!.canUndo()).toBe(false);
		windows.activate(windows.list[0]!);
		expect(core.activeSheet).toBe(0);
		core.session!.setCellInput(0, 0, 0, 'changed');
		windows.activate(windows.list[1]!);
		expect(core.activeSheet).toBe(1);
		expect(core.selection.get().active).toEqual({ row: 4, col: 2 });
		expect(core.ctx.windowViews!()!.viewOf(book.sheets[1]!).freeze?.rows).toBe(1);
	});

	it('arranges, compares, hides, unhides and closes windows', async () => {
		const { core, run, element } = mount();
		await run('view.new-window');
		const windows = core.windows!;
		const frames = () => element.shadowRoot!.querySelectorAll('.xve-window');
		windows.arrange('vertical');
		expect(frames()).toHaveLength(2);
		// Only the window in use takes input, and only it is the `grid` part.
		expect(element.shadowRoot!.querySelectorAll('.xve-windows [part~="grid"]')).toHaveLength(1);
		await run('view.side-by-side');
		expect(windows.sideBySide).toBe(true);
		await run('view.side-by-side');
		expect(windows.sideBySide).toBe(false);
		expect(frames()).toHaveLength(1);
		await run('view.hide-window');
		expect(windows.active).toBe(windows.list[0]);
		expect(core.commands.isEnabled('view.hide-window')).toBe(false);
		expect(core.commands.isEnabled('view.unhide-window')).toBe(true);
		windows.activate(windows.hidden[0]!);
		expect(windows.hidden).toHaveLength(0);
		expect(windows.close(windows.list[0]!)).toBe(false);
		expect(windows.close(windows.list[1]!)).toBe(true);
		expect(windows.list).toHaveLength(1);
		expect(element.shadowRoot!.querySelector('.xve-windows')).toBeNull();
		expect(element.shadowRoot!.querySelector('.xve-workspace > .xve-grid-host')).not.toBeNull();
	});

	it('turns Synchronous Scrolling off and on while two windows are compared', async () => {
		const { core, run } = mount();
		const checked = (id: string) => core.commands.get(`view.${id}`)?.checked?.(core.ctx);
		await run('view.new-window');
		expect(core.commands.isEnabled('view.synchronous-scrolling')).toBe(false);
		expect(core.commands.isEnabled('view.reset-window-position')).toBe(false);
		await run('view.side-by-side');
		const windows = core.windows!;
		expect(checked('synchronous-scrolling')).toBe(true);
		await run('view.synchronous-scrolling');
		expect(checked('synchronous-scrolling')).toBe(false);
		// It stays off when the other window takes the focus, and comes back with the next comparison.
		windows.activate(windows.list[0]!);
		expect(windows.sideBySide).toBe(true);
		expect(windows.scrollTogether).toBe(false);
		await run('view.synchronous-scrolling');
		expect(windows.scrollTogether).toBe(true);
		await run('view.synchronous-scrolling');
		await run('view.side-by-side');
		expect(windows.scrollTogether).toBe(false);
		expect(core.commands.isEnabled('view.synchronous-scrolling')).toBe(false);
		await run('view.side-by-side');
		expect(windows.scrollTogether).toBe(true);
	});

	it('sizes the compared windows and resets their position', async () => {
		const { core, run, element } = mount();
		await run('view.new-window');
		await run('view.side-by-side');
		const windows = core.windows!;
		const root = element.shadowRoot!;
		const area = root.querySelector<HTMLElement>('.xve-windows')!;
		for (const side of ['clientWidth', 'clientHeight'])
			Object.defineProperty(area, side, { value: 400, configurable: true });
		const bar = () => root.querySelector<HTMLElement>('.xve-window-divider')!;
		const heights = () =>
			[...root.querySelectorAll<HTMLElement>('.xve-window')].map((frame) => frame.style.height);
		const press = (key: string) =>
			bar().dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
		expect(bar().getAttribute('aria-orientation')).toBe('horizontal');
		expect(bar().getAttribute('aria-label')).toBe('Resize the windows');
		press('ArrowDown');
		expect(heights()).toEqual(['54%', '46%']);
		press('End');
		expect(heights()).toEqual(['80%', '20%']);
		// The sizes stay when the other window takes the focus.
		windows.activate(windows.list[0]!);
		expect(heights()).toEqual(['80%', '20%']);
		expect(bar().getAttribute('aria-valuenow')).toBe('80');
		await run('view.reset-window-position');
		expect(heights()).toEqual(['50%', '50%']);
		// Arrange All places the compared windows another way; they are still compared.
		windows.arrange('vertical');
		expect(windows.sideBySide).toBe(true);
		expect(bar().getAttribute('aria-orientation')).toBe('vertical');
		windows.arrange('cascade');
		expect(bar()).toBeNull();
		await run('view.reset-window-position');
		expect(bar().getAttribute('aria-orientation')).toBe('horizontal');
	});

	it('says that Arrange All arranges the windows of the active workbook', async () => {
		const { run, element } = mount();
		await run('view.new-window');
		void run('view.arrange-all');
		const dialog = () => element.shadowRoot!.querySelector('[data-dialog="arrange-windows"]');
		await vi.waitFor(() => expect(dialog()).not.toBeNull());
		const own = dialog()!.querySelector<HTMLInputElement>(
			'[aria-label="Windows of active workbook"]',
		)!;
		expect([own.checked, own.disabled]).toEqual([true, true]);
		expect(dialog()!.querySelector(`#${own.getAttribute('aria-describedby')}`)?.textContent).toBe(
			'The editor shows one workbook, so only its windows are arranged.',
		);
	});

	it('saves what is typed in Page Layout in the sheet it was typed in', async () => {
		const { core, run, element, book } = mount();
		await run('view.new-window');
		const windows = core.windows!;
		windows.activate(windows.list[0]!);
		core.setActiveSheet(1);
		windows.activate(windows.list[1]!);
		setViewMode(core.ctx, 'pageLayout');
		const root = element.shadowRoot!.querySelector('.xpl-root')!;
		const begin = async () => {
			await new Promise((resolve) => setTimeout(resolve, 60));
			root.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
			return element.shadowRoot!.querySelector<HTMLInputElement>('.xpl-edit')!;
		};
		(await begin()).value = 'typed';
		windows.activate(windows.list[0]!);
		expect(core.activeSheet).toBe(1);
		expect(getCell(book.sheets[0]!, 0, 0)?.value).toBe('typed');
		expect(getCell(book.sheets[1]!, 0, 0)).toBeUndefined();
	});

	it('opens the file on the sheet of its first window', async () => {
		const { core, run, book } = mount();
		await run('view.new-window');
		const windows = core.windows!;
		core.session!.addSheet('Three', 0);
		expect(book.sheets[book.activeSheet]!.name).toBe('One');
		core.setActiveSheet(0);
		core.session!.setCellInput(2, 0, 0, 'x');
		core.session!.deleteSheet(1);
		expect(core.activeSheet).toBe(0);
		// The sheet of the first window is gone: the first one that is left stands in for it.
		expect(book.activeSheet).toBe(0);
		core.session!.undo();
		expect(book.sheets[book.activeSheet]!.name).toBe('One');
		core.session!.undo();
		core.session!.undo();
		expect(book.sheets.map((sheet) => sheet.name)).toEqual(['One', 'Two']);
		expect(book.sheets[book.activeSheet]!.name).toBe('One');
		windows.activate(windows.list[0]!);
		expect(core.activeSheet).toBe(0);
	});

	it('goes back to one window when another workbook is shown', async () => {
		const { core, run, element } = mount();
		await run('view.new-window');
		element.workbook = createWorkbook({ sheets: ['Other'] });
		expect(core.windows).toBeUndefined();
		expect(core.ctx.windowViews!()).toBeUndefined();
		expect(element.shadowRoot!.querySelector('.xve-windows')).toBeNull();
	});
});

it('scrolls two windows together from where each stands', () => {
	const make = (top: number) => {
		const el = document.createElement('div');
		let at = top;
		Object.defineProperty(el, 'scrollTop', {
			get: () => at,
			set: (value: number) => {
				at = value;
			},
		});
		return el;
	};
	const a = make(100);
	const b = make(20);
	const off = linkScrolling(a, b);
	a.scrollTop = 160;
	a.dispatchEvent(new Event('scroll'));
	expect(b.scrollTop).toBe(80);
	b.dispatchEvent(new Event('scroll'));
	expect(a.scrollTop).toBe(160);
	off();
	a.scrollTop = 0;
	a.dispatchEvent(new Event('scroll'));
	expect(b.scrollTop).toBe(80);
});

it('scrolls windows of different directions to the same columns', () => {
	const [a, b] = [document.createElement('div'), document.createElement('div')];
	mounted.push(a, b);
	document.body.append(a, b);
	b.style.direction = 'rtl';
	a.scrollLeft = 100;
	b.scrollLeft = -40;
	const off = linkScrolling(a, b);
	a.scrollLeft = 160;
	a.dispatchEvent(new Event('scroll'));
	expect(b.scrollLeft).toBe(-100);
	b.dispatchEvent(new Event('scroll'));
	b.scrollLeft = -50;
	b.dispatchEvent(new Event('scroll'));
	expect(a.scrollLeft).toBe(110);
	a.dispatchEvent(new Event('scroll'));
	// Turning a sheet round shows the same columns: the other window stays.
	a.style.direction = 'rtl';
	a.scrollLeft = -110;
	a.dispatchEvent(new Event('scroll'));
	expect(b.scrollLeft).toBe(-50);
	off();
});
