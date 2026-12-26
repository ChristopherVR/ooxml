// Acceptance workbooks with sheet views and icon rules of the Excel 2010 sets, all made through an
// edit session. Used by `xlsx-acceptance-build.ts`.
import { parseRange } from '../xlsx/address';
import { peer, sync } from '../xlsx/collab/test-support/peers';
import { createEditSession, type EditSession } from '../xlsx/edit/index';
import type { ConditionalRule, DifferentialStyle, FilterCriteria, Workbook } from '../xlsx/model';
import { loadXlsx } from '../xlsx/read/index';
import { iconThresholds } from '../xlsx/ui/commands/cf-presets';
import { createWorkbook } from '../xlsx/workbook';
import { saveXlsx } from '../xlsx/write/index';

type Build = [string, () => Promise<Workbook> | Workbook];

const RED = { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FFFF0000' } } as const;
const red: DifferentialStyle = { fill: { ...RED, bgColor: RED.fgColor } };
const blue: DifferentialStyle = { font: { color: { rgb: 'FF0000FF' } } };
const icons = (iconSet: string, count: number, priority = 1): ConditionalRule => ({
	type: 'iconSet',
	iconSet,
	priority,
	thresholds: iconThresholds(count),
});

/** Item, Score and Day in A1:C9, as an AutoFilter list or as a table. */
function list(asTable: boolean) {
	const wb = createWorkbook({ sheets: ['Data'] });
	const s = createEditSession(wb, { autoRowHeight: false });
	const scores = [3, 1, 4, 1, 5, 9, 2, 6];
	s.setRangeValues(0, { row: 0, col: 0 }, [
		['Item', 'Score', 'Day'],
		...scores.map((score, i) => [`item ${i + 1}`, score, 45_700 + i * 20]),
	]);
	s.applyStyle(0, [parseRange('C2:C9')!], { numFmt: 'yyyy-mm-dd' });
	s.applyStyle(0, [parseRange('B3')!, parseRange('B6')!], { fill: RED });
	s.applyStyle(0, [parseRange('A4')!, parseRange('A7')!], {
		font: { color: { rgb: 'FF0000FF' } },
	});
	s.addConditionalFormat(0, {
		ranges: [parseRange('B2:B9')!],
		rules: [icons('3Stars', 3)],
	});
	const table = asTable ? s.createTable(0, parseRange('A1:C9')!, true).name : undefined;
	if (!asTable) s.setAutoFilter(0, parseRange('A1:C9')!);
	return { wb, s, table };
}

/** Adds a view, changes it and leaves the sheet in the Default state. */
function view(s: EditSession, name: string, change: () => void): void {
	const id = s.saveNamedSheetView(0, name);
	s.showNamedSheetView(0, id);
	change();
	s.showNamedSheetView(0);
}

function views(asTable: boolean): Workbook {
	const { wb, s, table } = list(asTable);
	const area = parseRange('A1:C9')!;
	const filter = (name: string, col: number, criteria: FilterCriteria) =>
		view(s, name, () => s.setFilterCriteria(0, col, criteria, table));
	const redFirst = { col: 1, sortOn: 'cellColor' as const, color: '#FF0000' };
	view(s, 'Red, then up', () => s.sort(0, area, [redFirst, { col: 1 }], true));
	view(s, 'Blue names last', () =>
		s.sort(0, area, [{ col: 0, sortOn: 'fontColor', color: '#0000FF', descending: true }], true),
	);
	view(s, 'Stars first', () =>
		s.sort(0, area, [{ col: 1, sortOn: 'icon', icon: { set: '3Stars', index: 2 } }], true),
	);
	filter('Red only', 1, { color: { cellColor: true, style: red } });
	filter('Blue only', 0, { color: { cellColor: false, style: blue } });
	filter('Full stars', 1, { icon: { iconSet: '3Stars', iconId: 2 } });
	filter('Large', 1, { custom: { conditions: [{ operator: 'greaterThan', value: '3' }] } });
	filter('Top three', 1, { top10: { top: true, percent: false, value: 3 } });
	filter('Above average', 1, { dynamic: { type: 'aboveAverage' } });
	filter('March', 2, { dateGroups: [{ year: 2025, month: 3, grouping: 'month' }] });
	return wb;
}

/** Filters by an icon of an Excel 2010 set outside a view: the sheet and the table part hold it. */
function iconFilter(asTable: boolean): Workbook {
	const { wb, s, table } = list(asTable);
	s.setFilterCriteria(0, 1, { icon: { iconSet: '3Stars', iconId: 0 } }, table);
	return wb;
}

function iconRules(): Workbook {
	const wb = createWorkbook({ sheets: ['Icons', 'Limits'] });
	const s = createEditSession(wb, { autoRowHeight: false });
	const column = Array.from({ length: 10 }, (_, i) => i + 1);
	s.setRangeValues(
		0,
		{ row: 0, col: 0 },
		column.map((value) => Array.from({ length: 8 }, () => value)),
	);
	const add = (ref: string, rule: ConditionalRule) =>
		s.addConditionalFormat(0, { ranges: [parseRange(ref)!], rules: [rule] });
	add('A1:A10', icons('3Stars', 3));
	add('B1:B10', icons('3Triangles', 3));
	add('C1:C10', icons('5Boxes', 5));
	add('D1:D10', { ...icons('3Arrows', 3), reverse: true, showValue: false } as ConditionalRule);
	add('E1:E10', {
		...icons('3TrafficLights1', 3),
		icons: [{ set: '3Stars', index: 0 }, null, { set: '5Boxes', index: 4 }],
	} as ConditionalRule);
	// A copy over other cells, and one rule given another area.
	s.paste(0, { row: 0, col: 9 }, s.copy(0, parseRange('A1:C10')!));
	const triangles = wb.sheets[0]!.conditionalFormats.findIndex(({ rules }) =>
		rules.some((rule) => rule.type === 'iconSet' && rule.iconSet === '3Triangles'),
	);
	s.replaceConditionalFormat(0, triangles, {
		...wb.sheets[0]!.conditionalFormats[triangles]!,
		ranges: [parseRange('G1:H10')!],
	});
	s.insertRows(0, 4, 1);
	return wb;
}

/** Two people add an icon rule to one sheet at the same moment. */
async function iconRulesAtOnce(): Promise<Workbook> {
	const start = createWorkbook({ sheets: ['Icons'] });
	createEditSession(start).setRangeValues(
		0,
		{ row: 0, col: 0 },
		Array.from({ length: 6 }, (_, i) => [i + 1, 6 - i]),
	);
	const bytes = await saveXlsx(start);
	const a = peer(await loadXlsx(bytes), undefined, 1);
	const b = peer(await loadXlsx(bytes), a, 2);
	a.edit.addConditionalFormat(0, { ranges: [parseRange('A1:A6')!], rules: [icons('3Stars', 3)] });
	b.edit.addConditionalFormat(0, { ranges: [parseRange('A1:B6')!], rules: [icons('5Boxes', 5)] });
	sync(a, b);
	return b.edit.workbook;
}

export const viewBuilds: Build[] = [
	['views-sheet.xlsx', () => views(false)],
	['views-table.xlsx', () => views(true)],
	['icon-filter-sheet.xlsx', () => iconFilter(false)],
	['icon-filter-table.xlsx', () => iconFilter(true)],
	['icon-rules.xlsx', iconRules],
	['icon-rules-at-once.xlsx', iconRulesAtOnce],
];
