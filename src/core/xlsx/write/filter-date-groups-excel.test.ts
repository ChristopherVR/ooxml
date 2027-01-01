import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import type { DateGroupItem, Worksheet } from '../model';
import { DEFAULT_STYLES, miniPackage, roundTrip, ws } from './mini-package-fixtures';

// Excel 16.0 build 20625 saved these calendar picks in an extension. January 1
// is a date for IDs 1 and 2, text for 3 and a General number for 6.
const styles = DEFAULT_STYLES.replace(
	/<cellXfs.*?<\/cellXfs>/,
	'<cellXfs count="4"><xf/><xf numFmtId="14"/><xf numFmtId="15"/><xf numFmtId="22"/></cellXfs>',
);
const data: [number | string, number][] = [
	[46023, 1],
	[46023, 2],
	['2026-01-01', 0],
	[46023.5, 1],
	[46024, 1],
	[46023, 0],
	['01/01/2026', 0],
	[46023.25, 3],
	[46083, 1],
	[46388, 1],
];
const ids = data.map((_, i) => i + 1);
const shown = (sheet: Worksheet) => ids.filter((id) => !sheet.rowInfo.get(id)?.hidden);
const extension =
	'<extLst><ext uri="{1AD28BCE-077C-4C59-8B6E-1921CE8616D4}" xmlns:xlrd2="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2">' +
	'<xlrd2:filterColumn><xlrd2:filters>ITEMS</xlrd2:filters></xlrd2:filterColumn></ext></extLst>';

function savedFilter(xml: string, visible: number[]) {
	const rows = data.map(([value, style], i) => {
		const attrs = typeof value === 'string' ? 't="str"' : `s="${style}"`;
		const hidden = visible.includes(i + 1) ? '' : ' hidden="1"';
		return `<row r="${i + 2}"${hidden}><c r="B${i + 2}" ${attrs}><v>${value}</v></c></row>`;
	});
	const filter = `<autoFilter ref="A1:B11"><filterColumn colId="1">${xml}</filterColumn></autoFilter>`;
	return miniPackage({ sheets: [{ name: 'S', xml: ws(rows.join(''), '', filter) }], styles });
}

describe('Excel calendar group filters', () => {
	const cases: [DateGroupItem, string, number[]][] = [
		[{ grouping: 'year', year: 2026 }, 'year="2026"', [1, 2, 4, 5, 8, 9]],
		[{ grouping: 'month', year: 2026, month: 1 }, 'year="2026" month="1"', [1, 2, 4, 5, 8]],
		[
			{ grouping: 'day', year: 2026, month: 1, day: 1 },
			'year="2026" month="1" day="1"',
			[1, 2, 4, 8],
		],
	];
	it.each(cases)(
		'reads, reapplies and clears %j without dropping the extension',
		async (group, attrs, visible) => {
			const item = `<xlrd2:dateGroupItem ${attrs} dateTimeGrouping="${group.grouping}"/>`;
			const bytes = await savedFilter(extension.replace('ITEMS', item), visible);
			const { again, part } = await roundTrip(bytes, (wb) => {
				const session = createEditSession(wb);
				session.setCellInput(0, 0, 1, 'Dates');
				session.reapplyFilter(0);
				expect(shown(wb.sheets[0]!)).toEqual(visible);
			});
			expect(await part('xl/worksheets/sheet1.xml')).toContain(item);
			const sheet = again.sheets[0]!;
			expect(sheet.autoFilter?.columns?.[0]?.dateGroups).toEqual([group]);
			expect(sheet.rowInfo.get(6)?.filteredOut).toBe(true);
			const edit = createEditSession(again);
			edit.setFilterCriteria(0, 1, undefined);
			expect(shown(sheet)).toEqual(ids);
			edit.setFilterCriteria(0, 1, { dateGroups: [group] });
			expect(shown(sheet)).toEqual(visible);
		},
	);

	it('does not treat a partially understood extension as a date-only filter', async () => {
		const xml = extension.replace(
			'ITEMS',
			'<xlrd2:dateGroupItem year="2026" dateTimeGrouping="year"/><xlrd2:other/>',
		);
		const { again, part } = await roundTrip(await savedFilter(xml, ids));
		expect(again.sheets[0]!.autoFilter?.columns?.[0]?.dateGroups).toBeUndefined();
		expect(await part('xl/worksheets/sheet1.xml')).toContain('<xlrd2:other/>');
	});
});
