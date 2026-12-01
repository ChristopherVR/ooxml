// @vitest-environment jsdom
// The drop-down lists at most 2,000 values, but (Select All) and OK must still
// cover every value of the column, so the rows hidden are exactly the rows the user unticked.
import { createWorkbook, parseRange } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import { openFilterMenu } from './filter-menu';
import { GridView } from './grid-view';
import { createTestContext } from './test-context';

afterEach(() => document.body.replaceChildren());

const VALUES = 2500;
const label = (i: number) => `v${String(i).padStart(4, '0')}`;

function setup() {
	const workbook = createWorkbook();
	const ctx = createTestContext(workbook);
	const session = ctx.session()!;
	const data: (string | number)[][] = [['Kind', 'Row']];
	for (let i = 0; i < VALUES; i++) data.push([label(i), i]);
	session.setRangeValues(0, { row: 0, col: 0 }, data);
	session.setAutoFilter(0, parseRange(`A1:B${VALUES + 1}`)!);
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	const open = (col: number) => {
		openFilterMenu(
			view,
			col,
			{ x: 0, y: 0, w: 80, h: 20 },
			() => {},
			() => {},
		);
		return view.view.querySelector<HTMLElement>('.xg-fmenu')!;
	};
	const sheet = workbook.sheets[0]!;
	const visible = () => {
		const rows: number[] = [];
		for (let row = 1; row <= VALUES; row++) if (!sheet.rowInfo.get(row)?.hidden) rows.push(row);
		return rows;
	};
	return { open, visible };
}

const click = (node: Element | null | undefined) =>
	node?.dispatchEvent(new MouseEvent('click', { bubbles: true }));

describe('AutoFilter checklist with more than 2,000 values', () => {
	it('(Select All) unticks, one tick and OK leave only that value visible', () => {
		const { open, visible } = setup();
		const menu = open(0);
		const selectAll = menu.querySelector<HTMLInputElement>('.xg-fm-all input')!;
		selectAll.checked = false;
		selectAll.dispatchEvent(new Event('change', { bubbles: true }));
		const boxes = [...menu.querySelectorAll<HTMLInputElement>('.xg-fm-list input')];
		boxes[3]!.checked = true;
		boxes[3]!.dispatchEvent(new Event('change', { bubbles: true }));
		click(menu.querySelector('.xg-fm-ok'));
		expect(visible()).toEqual([4]); // data row 4 holds v0003
	});

	it('unticking one listed value hides only that value', () => {
		const { open, visible } = setup();
		const menu = open(0);
		const box = menu.querySelector<HTMLInputElement>('.xg-fm-list input')!;
		box.checked = false;
		box.dispatchEvent(new Event('change', { bubbles: true }));
		click(menu.querySelector('.xg-fm-ok'));
		expect(visible()).toHaveLength(VALUES - 1);
		expect(visible()).not.toContain(1);
	});

	it('says that the list is cut and where the rest is', () => {
		const { open } = setup();
		const menu = open(0);
		expect(menu.querySelectorAll('.xg-fm-list li')).toHaveLength(2001);
		expect(menu.querySelector('.xg-fm-list li:first-child')?.textContent).toBe(
			'Showing the first 2000 of 2500 values. Search to narrow the list.',
		);
	});

	it('(Select All) ticked again after unticking clears the filter', () => {
		const { open, visible } = setup();
		const menu = open(0);
		const selectAll = menu.querySelector<HTMLInputElement>('.xg-fm-all input')!;
		for (const on of [false, true]) {
			selectAll.checked = on;
			selectAll.dispatchEvent(new Event('change', { bubbles: true }));
		}
		click(menu.querySelector('.xg-fm-ok'));
		expect(visible()).toHaveLength(VALUES);
	});

	it('a search keeps every match, listed or not, and nothing else', () => {
		const { open, visible } = setup();
		const menu = open(0);
		const search = menu.querySelector<HTMLInputElement>('input[type=search]')!;
		search.value = 'v'; // matches all 2,500 values, 500 of them past the listed 2,000
		search.dispatchEvent(new Event('input', { bubbles: true }));
		const selectAll = menu.querySelector<HTMLInputElement>('.xg-fm-all input')!;
		expect(selectAll.checked).toBe(true);
		expect(selectAll.indeterminate).toBe(false);
		click(menu.querySelector('.xg-fm-ok'));
		expect(visible()).toHaveLength(VALUES);
		const narrow = open(0);
		const again = narrow.querySelector<HTMLInputElement>('input[type=search]')!;
		again.value = 'v24'; // v2400 to v2499: all past the listed values of the whole column
		again.dispatchEvent(new Event('input', { bubbles: true }));
		click(narrow.querySelector('.xg-fm-ok'));
		expect(visible()).toHaveLength(100);
		expect(visible()[0]).toBe(2401);
	});

	it('keeps (Select All) in step with the ticks over all 2,500 values', () => {
		const { open } = setup();
		const menu = open(0);
		const selectAll = menu.querySelector<HTMLInputElement>('.xg-fm-all input')!;
		const box = menu.querySelector<HTMLInputElement>('.xg-fm-list input')!;
		expect([selectAll.checked, selectAll.indeterminate]).toEqual([true, false]);
		box.checked = false;
		box.dispatchEvent(new Event('change', { bubbles: true }));
		expect([selectAll.checked, selectAll.indeterminate]).toEqual([false, true]);
		box.checked = true;
		box.dispatchEvent(new Event('change', { bubbles: true }));
		expect([selectAll.checked, selectAll.indeterminate]).toEqual([true, false]);
		// (Select All) off ticks nothing, then one listed value ticked is "some".
		selectAll.checked = false;
		selectAll.dispatchEvent(new Event('change', { bubbles: true }));
		expect([selectAll.checked, selectAll.indeterminate]).toEqual([false, false]);
		const first = menu.querySelector<HTMLInputElement>('.xg-fm-list input')!;
		first.checked = true;
		first.dispatchEvent(new Event('change', { bubbles: true }));
		expect([selectAll.checked, selectAll.indeterminate]).toEqual([false, true]);
	});
});
