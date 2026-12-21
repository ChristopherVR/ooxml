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
