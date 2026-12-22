import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { loadXlsx } from '../read/load';
import type { DifferentialStyle, Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/save';
import { createEditSession } from './session';

const FILL = { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FFFF0000' } } as const;
const RED: DifferentialStyle = { fill: { ...FILL, bgColor: FILL.fgColor } };

function session() {
	const edit = createEditSession(createWorkbook({ sheets: ['Data'] }), { autoRowHeight: false });
	edit.setRangeValues(0, { row: 0, col: 0 }, [['Item'], ['a'], ['b'], ['c']]);
	edit.applyStyle(0, [parseRange('A3')!], { fill: FILL });
	edit.setAutoFilter(0, parseRange('A1:A4')!);
	return edit;
}

const hidden = (workbook: Workbook) =>
	[...workbook.sheets[0]!.rowInfo].filter(([, info]) => info.hidden).map(([row]) => row);

const viewPart = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const name = Object.keys(zip.files).find((part) => part.startsWith('xl/namedSheetViews/'))!;
	return { zip, name, xml: await zip.file(name)!.async('string') };
};

describe('colour and icon filters in a sheet view', () => {
	it('saves a colour filter with its own format and applies it after reopening', async () => {
		const edit = session();
		edit.setFilterCriteria(0, 0, { color: { cellColor: true, style: RED } });
		expect(hidden(edit.workbook)).toEqual([1, 3]);
		const id = edit.saveNamedSheetView(0, 'Red');
		edit.setFilterCriteria(0, 0, undefined);
		expect(hidden(edit.workbook)).toEqual([]);

		const saved = await saveXlsx(edit.workbook);
		const { xml } = await viewPart(saved);
		// CT_ColumnFilter: the dxf comes before the filter that uses it.
		expect(xml).toMatch(/<nsv:columnFilter[^>]*><nsv:dxf>.*<\/nsv:dxf><nsv:filter/s);
		const again = createEditSession(await loadXlsx(saved));
		const view = again.workbook.sheets[0]!.namedSheetViews![0]!;
		expect(view.filters?.[0]?.columns[0]?.color?.style?.fill).toBeDefined();
		again.showNamedSheetView(0, id);
		expect(hidden(again.workbook)).toEqual([1, 3]);
		again.showNamedSheetView(0);
		expect(hidden(again.workbook)).toEqual([]);
	});

	it('reads an icon filter and keeps a colour filter without its format unapplied', async () => {
		const edit = session();
		edit.setFilterCriteria(0, 0, { icon: { iconSet: '3Arrows', iconId: 1 } });
		edit.saveNamedSheetView(0, 'Icons');
		const { zip, name, xml } = await viewPart(await saveXlsx(edit.workbook));
		expect(xml).toContain('iconSet="3Arrows"');
		const load = async () =>
			(await loadXlsx(await zip.generateAsync({ type: 'uint8array' }))).sheets[0]!
				.namedSheetViews![0]!;
		expect((await load()).filters?.[0]?.columns[0]?.icon).toEqual({
			iconSet: '3Arrows',
			iconId: 1,
		});
		zip.file(name, xml.replace(/<iconFilter[^>]*\/>/, '<colorFilter dxfId="0"/>'));
		expect((await load()).filters).toBeUndefined();
	});

	it('returns to the rows Default had hidden, without filtering a changed value again', () => {
		const edit = session();
		const id = edit.saveNamedSheetView(0, 'All');
		edit.setFilterCriteria(0, 0, { values: ['a'] });
		edit.showNamedSheetView(0, id);
		expect(hidden(edit.workbook)).toEqual([]);
		edit.setRangeValues(0, { row: 1, col: 0 }, [['z']]);
		edit.showNamedSheetView(0);
		expect(hidden(edit.workbook)).toEqual([2, 3]);
		expect(edit.workbook.sheets[0]!.activeNamedView).toBeUndefined();
	});
});

describe('table criteria and colour sorts in a sheet view', () => {
	const table = () => {
		const edit = createEditSession(createWorkbook({ sheets: ['Data'] }), { autoRowHeight: false });
		edit.setRangeValues(0, { row: 0, col: 0 }, [['Item'], [3], [1], [2]]);
		edit.applyStyle(0, [parseRange('A4')!], { fill: FILL });
		edit.createTable(0, parseRange('A1:A4')!, true);
		return edit;
	};
	const name = (workbook: Workbook) => workbook.sheets[0]!.tables[0]!.name;
	const values = (workbook: Workbook) =>
		[1, 2, 3].map((row) => workbook.sheets[0]!.rows.get(row)?.get(0)?.value);

	it('keeps the criteria of a table column in the view and out of the table part', async () => {
		const edit = table();
		const id = edit.saveNamedSheetView(0, 'Large');
		edit.showNamedSheetView(0, id);
		const custom = { conditions: [{ operator: 'greaterThan' as const, value: '1' }] };
		edit.setFilterCriteria(0, 0, { custom }, name(edit.workbook));
		expect(hidden(edit.workbook)).toEqual([2]);
		const column = () => edit.workbook.sheets[0]!.tables[0]!.columns[0]!;
		expect(column().filter).toBeUndefined();
		expect(column().viewCriteria).toEqual({ custom });

		const saved = await saveXlsx(edit.workbook);
		const zip = await JSZip.loadAsync(saved);
		expect(await zip.file('xl/tables/table1.xml')!.async('string')).not.toContain('customFilter');
		edit.showNamedSheetView(0);
		expect(column().viewCriteria).toBeUndefined();
		expect(hidden(edit.workbook)).toEqual([]);

		const again = createEditSession(await loadXlsx(saved));
		expect(again.workbook.sheets[0]!.namedSheetViews![0]!.filters?.[0]?.columns).toEqual([
			{ offset: 0, custom },
		]);
		again.showNamedSheetView(0, id);
		expect(hidden(again.workbook)).toEqual([2]);
	});

	it('applies top 10 and colour criteria to a table', () => {
		const edit = table();
		edit.showNamedSheetView(0, edit.saveNamedSheetView(0, 'Mine'));
		const top10 = { top: true, percent: false, value: 1 };
		edit.setFilterCriteria(0, 0, { top10 }, name(edit.workbook));
		expect(hidden(edit.workbook)).toEqual([2, 3]);
		edit.setFilterCriteria(0, 0, { color: { cellColor: true, style: RED } }, name(edit.workbook));
		expect(hidden(edit.workbook)).toEqual([1, 2]);
		edit.setFilterCriteria(0, 0, undefined, name(edit.workbook));
		expect(hidden(edit.workbook)).toEqual([]);
	});

	it('sorts a view by cell colour and saves the format with the level', async () => {
		const edit = table();
		const id = edit.saveNamedSheetView(0, 'Red first');
		edit.showNamedSheetView(0, id);
		edit.sort(0, parseRange('A1:A4')!, [{ col: 0, sortOn: 'cellColor', color: '#FF0000' }], true);
		expect(values(edit.workbook)).toEqual([2, 3, 1]);
		const saved = await saveXlsx(edit.workbook);
		const { xml, zip, name: part } = await viewPart(saved);
		// CT_SortRule: the dxf comes before the condition that uses it.
		expect(xml).toMatch(
			/<nsv:sortRule[^>]*><nsv:dxf>.*<\/nsv:dxf><nsv:sortCondition sortBy="cellColor" ref="A2:A4" dxfId="\d+"\/>/s,
		);
		const again = createEditSession(await loadXlsx(saved));
		expect(values(again.workbook)).toEqual([3, 1, 2]);
		again.showNamedSheetView(0, id);
		expect(values(again.workbook)).toEqual([2, 3, 1]);
		again.showNamedSheetView(0);
		expect(values(again.workbook)).toEqual([3, 1, 2]);
		// Without its format the level says nothing, so the view is kept and not applied.
		zip.file(part, xml.replace(/<nsv:dxf>.*<\/nsv:dxf>/s, ''));
		const bare = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		expect(bare.sheets[0]!.namedSheetViews![0]!.filters).toBeUndefined();
	});

	it('reads an icon level', async () => {
		const edit = table();
		const id = edit.saveNamedSheetView(0, 'Icons');
		edit.showNamedSheetView(0, id);
		const icon = { set: '3Arrows', index: 2 };
		edit.sort(0, parseRange('A1:A4')!, [{ col: 0, sortOn: 'icon', icon, descending: true }], true);
		const back = await loadXlsx(await saveXlsx(edit.workbook));
		expect(back.sheets[0]!.namedSheetViews![0]!.filters?.[0]?.sort).toEqual({
			levels: [{ offset: 0, descending: true, sortBy: 'icon', iconSet: '3Arrows', iconId: 2 }],
		});
	});
});
