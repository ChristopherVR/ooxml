// Pairs of edits that need a decision, one for each kind of content of a workbook. They start from
// files that Excel saved. The tests settle each of them both ways.
import { readFileSync } from 'node:fs';
import { openZip } from '../../opc/zip-limits';
import type { MergeOverlapStep } from '../../text/merge-overlap';
import type { CellRange } from '../address';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/load';
import { saveXlsx } from '../write/save';
import { parseKey, readEntries } from './merge-entries';
import { prepareVersions } from './merge-prepare';
import { changedEntries, type ThreeEntries, valuesAt } from './merge-walk';

export type Session = ReturnType<typeof createEditSession>;
type Edit = (session: Session) => unknown;
export interface MergeCase {
	name: string;
	file: string;
	/** An edit that the file gets before both versions start from it. */
	start?: Edit;
	mine?: Edit;
	theirs?: Edit;
	/** The last step of the place of each overlap. */
	kinds: MergeOverlapStep['kind'][];
	/** A text of a part that each version replaces, for what no edit session changes. */
	part?: { name: string; find: string; mine: string; theirs: string };
	/** Where each version also changes something of its own; the last sheet when not set. */
	extra?: number;
}

const UNKNOWN_EXTENSION =
	'<extLst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><ext uri="urn:new"/></extLst>';
const FEATURES = 'excel-features.xlsx';
const MAIN = 0;
const SECOND = 1;
const area = (text: string): CellRange => parseRange(text)!;
const type =
	(sheet: number, row: number, col: number, text: string): Edit =>
	(own) =>
		own.setCellInput(sheet, row, col, text);
const all =
	(...edits: Edit[]): Edit =>
	(own) =>
		edits.forEach((edit) => edit(own));
const rule = (range: string, value: string) => (own: Session) =>
	own.addConditionalFormat(MAIN, {
		ranges: [area(range)],
		rules: [
			{
				type: 'cellIs',
				operator: 'lessThan',
				formulas: [value],
				style: { font: { bold: true } },
				priority: 9,
			},
		],
	});
const validation = (max: string) => (own: Session) =>
	own.setDataValidation(
		MAIN,
		{ ranges: [area('G2:G6')], type: 'whole', formula1: '1', formula2: max },
		area('G2:G6'),
	);

export const MERGE_CASES: MergeCase[] = [
	{
		name: 'table-header',
		file: FEATURES,
		mine: type(SECOND, 0, 1, 'Revenue'),
		theirs: type(SECOND, 0, 1, 'Turnover'),
		kinds: ['table'],
	},
	{
		name: 'table-definition',
		file: FEATURES,
		mine: (own) => own.updateTable(SECOND, 'SalesTable', { styleName: 'TableStyleDark1' }),
		theirs: (own) => own.updateTable(SECOND, 'SalesTable', { styleName: 'TableStyleLight9' }),
		kinds: ['table'],
	},
	{
		name: 'table-renamed-and-used',
		file: FEATURES,
		mine: (own) => own.updateTable(SECOND, 'SalesTable', { name: 'Orders', displayName: 'Orders' }),
		theirs: type(MAIN, 20, 0, '=SUM(SalesTable[Sales])'),
		kinds: ['table'],
	},
	{
		name: 'array-formula',
		file: FEATURES,
		start: type(MAIN, 20, 1, '=SEQUENCE(3)'),
		mine: type(MAIN, 20, 1, '=SEQUENCE(4)'),
		theirs: type(MAIN, 20, 1, '=SEQUENCE(5)*2'),
		kinds: ['cells'],
	},
	{
		name: 'spill-and-a-value-in-it',
		file: FEATURES,
		mine: type(MAIN, 20, 1, '=SEQUENCE(4)'),
		theirs: type(MAIN, 22, 1, 'in the way'),
		kinds: ['cells'],
	},
	{
		name: 'comment-thread',
		file: 'excel-threaded-comments.xlsx',
		mine: (own) => own.setCommentReply(0, { row: 1, col: 1 }, 0, 'Reply of mine'),
		theirs: (own) => own.setCommentReply(0, { row: 1, col: 1 }, 0, 'Reply of theirs'),
		kinds: ['thread'],
	},
	{
		name: 'sheet-name',
		file: FEATURES,
		mine: (own) => own.renameSheet(MAIN, 'Overview'),
		theirs: (own) => own.renameSheet(MAIN, 'Summary'),
		kinds: ['settings'],
	},
	{
		name: 'sheet-removed',
		file: FEATURES,
		mine: (own) => own.deleteSheet(SECOND),
		theirs: type(SECOND, 1, 1, '999'),
		kinds: ['sheet'],
		extra: MAIN,
	},
	{
		name: 'sheet-order',
		file: FEATURES,
		mine: (own) => own.moveSheet(0, 1),
		theirs: (own) => own.moveSheet(0, 2),
		kinds: ['settings'],
	},
	{
		name: 'defined-name',
		file: FEATURES,
		mine: (own) => own.setDefinedName({ name: 'Rate', formula: 'Main!$C$3' }),
		theirs: (own) => own.setDefinedName({ name: 'Rate', formula: 'Main!$C$4' }),
		kinds: ['definedName'],
	},
	{
		name: 'defined-name-removed-and-used',
		file: FEATURES,
		mine: (own) => own.deleteDefinedName('Rate'),
		theirs: type(MAIN, 21, 0, '=Rate*2'),
		kinds: ['definedName'],
	},
	{
		name: 'filter',
		file: FEATURES,
		start: (own) => own.setAutoFilter(MAIN, area('A1:E6')),
		mine: (own) => own.filterColumn(MAIN, 0, ['Apple', 'Date']),
		theirs: (own) => own.filterColumn(MAIN, 0, ['Cherry']),
		kinds: ['filter'],
	},
	{
		name: 'table-filter',
		file: FEATURES,
		mine: (own) => own.setFilterCriteria(SECOND, 0, { values: ['North'] }, 'SalesTable'),
		theirs: (own) => own.setFilterCriteria(SECOND, 0, { values: ['South', 'West'] }, 'SalesTable'),
		kinds: ['table'],
	},
	{
		name: 'conditional-format',
		file: FEATURES,
		mine: rule('D2:D6', '20'),
		theirs: rule('D2:D6', '50'),
		kinds: ['conditionalFormatting'],
	},
	{
		name: 'data-validation',
		file: FEATURES,
		mine: validation('20'),
		theirs: validation('30'),
		kinds: ['validation'],
	},
	{
		name: 'merged-cells',
		file: FEATURES,
		mine: (own) => own.merge(MAIN, area('A20:B21'), 'all' as never),
		theirs: (own) => own.merge(MAIN, area('B21:C22'), 'all' as never),
		kinds: ['cells'],
	},
	{
		name: 'merged-over-a-value',
		file: FEATURES,
		mine: (own) => own.merge(MAIN, area('A20:B21'), 'all' as never),
		theirs: type(MAIN, 20, 1, 'hidden by it'),
		kinds: ['cells'],
	},
	{
		name: 'link',
		file: FEATURES,
		mine: (own) => own.setHyperlink(MAIN, area('H2'), { target: 'https://example.org/mine' }),
		theirs: (own) => own.setHyperlink(MAIN, area('H2'), { target: 'https://example.org/theirs' }),
		kinds: ['object'],
	},
	{
		name: 'chart',
		file: FEATURES,
		mine: (own) => own.updateChart(SECOND, 0, { title: 'Mine' }),
		theirs: (own) => own.updateChart(SECOND, 0, { title: 'Theirs' }),
		kinds: ['object'],
	},
	{
		name: 'chart-only',
		file: 'excel-control-chars.xlsx',
		mine: (own) => own.updateChart(0, 0, { title: 'Mine' }),
		theirs: (own) => own.updateChart(0, 0, { title: 'Theirs' }),
		kinds: ['object'],
	},
	{
		name: 'picture-removed-and-moved',
		file: 'openpyxl-features.xlsx',
		mine: (own) => own.deleteDrawing(1, 3),
		theirs: (own) =>
			own.setDrawingAnchor(1, 3, {
				from: { row: 30, col: 2, rowOffset: 0, colOffset: 0 },
				ext: { cx: 500_000, cy: 500_000 },
			}),
		kinds: ['object'],
		extra: 0,
	},
	{
		name: 'slicer',
		file: 'excel-slicer-table.xlsx',
		mine: (own) => own.updateSlicer(sliced(own), { caption: 'Mine', columnCount: 2 }),
		theirs: (own) => own.updateSlicer(sliced(own), { caption: 'Theirs' }),
		kinds: ['object'],
	},
	{
		name: 'pivot-table',
		file: 'excel-pivot-shared-cache-sheets.xlsx',
		mine: (own) => own.updatePivotTable(1, 'CalcPivot', { layout: 'tabular' }),
		theirs: (own) => own.updatePivotTable(1, 'CalcPivot', { layout: 'outline' }),
		kinds: ['object'],
	},
	{
		name: 'smart-art-sheet',
		file: 'excel-smartart.xlsx',
		mine: (own) => own.deleteDrawing(0, 0),
		theirs: (own) =>
			own.setDrawingAnchor(0, 0, {
				from: { row: 30, col: 2, rowOffset: 0, colOffset: 0 },
				to: { row: 45, col: 9, rowOffset: 0, colOffset: 0 },
			}),
		kinds: ['smartArt'],
	},
	{
		name: 'page-setup',
		file: FEATURES,
		mine: (own) => own.setPageSetup(MAIN, { orientation: 'portrait' }),
		theirs: (own) => own.setPageSetup(MAIN, { orientation: undefined }),
		kinds: ['settings'],
	},
	{
		name: 'sheet-protection',
		file: FEATURES,
		mine: (own) => own.setSheetProtection(MAIN, { sheet: true }, 'one'),
		theirs: (own) => own.setSheetProtection(MAIN, { sheet: true }, 'two'),
		kinds: ['settings'],
	},
	{
		name: 'document-title',
		file: FEATURES,
		mine: (own) => void (own.workbook.properties.title = 'Mine'),
		theirs: (own) => void (own.workbook.properties.title = 'Theirs'),
		kinds: ['settings'],
	},
	{
		name: 'default-style',
		file: FEATURES,
		mine: (own) => defaultSize(own.workbook, 14),
		theirs: (own) => defaultSize(own.workbook, 9),
		kinds: ['style'],
	},
	{
		name: 'comment-thread-new',
		file: FEATURES,
		mine: (own) => own.setComment(MAIN, { row: 4, col: 0 }, 'Mine', 'Ann', true),
		theirs: (own) => own.setComment(MAIN, { row: 4, col: 0 }, 'Theirs', 'Bob', true),
		kinds: ['thread'],
	},
	{
		name: 'connection',
		file: 'excel-connections-oledb.xlsx',
		part: {
			name: 'xl/connections.xml',
			find: 'Describe A',
			mine: 'Described by me',
			theirs: 'Described by them',
		},
		kinds: ['connection'],
	},
	{
		name: 'external-link',
		file: 'excel-external-links.xlsx',
		part: {
			name: 'xl/externalLinks/externalLink1.xml',
			find: '<v>5</v>',
			mine: '<v>6</v>',
			theirs: '<v>7</v>',
		},
		kinds: ['connection'],
	},
	{
		name: 'theme',
		file: FEATURES,
		part: { name: 'xl/theme/theme1.xml', find: '156082', mine: 'AA0000', theirs: '0000AA' },
		kinds: ['settings'],
	},
	{
		name: 'pivot-cache',
		file: 'excel-pivot-shared-cache.xlsx',
		mine: (own) => own.updatePivotTable(0, 'CalcPivot', { layout: 'tabular' }),
		theirs: (own) => own.updatePivotTable(0, 'RegionPivot', { layout: 'outline' }),
		kinds: ['object'],
	},
	{
		name: 'workbook-protection',
		file: FEATURES,
		mine: (own) => own.setWorkbookProtection(true, 'one'),
		theirs: (own) => own.setWorkbookProtection(true, 'two'),
		kinds: ['settings'],
	},
	{
		name: 'sheet-tab-color',
		file: FEATURES,
		mine: (own) => own.setTabColor(MAIN, { rgb: 'FFAA0000' }),
		theirs: (own) => own.setTabColor(MAIN, { rgb: 'FF0000AA' }),
		kinds: ['settings'],
	},
	{
		name: 'cells-with-formats',
		file: FEATURES,
		mine: all(type(MAIN, 1, 1, '4'), type(MAIN, 5, 0, 'Fig')),
		theirs: all(type(MAIN, 1, 1, '5'), type(MAIN, 5, 0, 'Grape')),
		kinds: ['cell', 'cell'],
	},
	{
		name: 'rows-sorted-and-edited',
		file: FEATURES,
		mine: (own) => own.sort(MAIN, area('A2:C6'), [{ col: 0, descending: true }], false),
		theirs: type(MAIN, 1, 2, '1.5'),
		kinds: ['rows'],
	},
	{
		name: 'rows-inserted-and-edited',
		file: FEATURES,
		mine: all((own) => own.insertRows(MAIN, 3, 1), type(MAIN, 3, 0, 'Coconut')),
		theirs: all(type(MAIN, 4, 1, '99'), type(MAIN, 21, 0, '=SUM(B2:B6)')),
		kinds: ['rows'],
	},
	{
		name: 'rows-inserted-under-a-changed-total',
		file: FEATURES,
		mine: all((own) => own.insertRows(MAIN, 3, 1), type(MAIN, 3, 1, '1')),
		theirs: type(MAIN, 7, 1, '=SUM(B2:B6)*2'),
		kinds: ['rows'],
	},
	{
		name: 'rows-inserted-under-a-changed-formula-of-another-sheet',
		file: FEATURES,
		start: type(2, 5, 0, '=Main!B5'),
		mine: (own) => own.insertRows(MAIN, 3, 1),
		theirs: type(2, 5, 0, '=Main!B5*2'),
		kinds: ['rows'],
	},
	{
		name: 'columns-deleted-and-edited',
		file: FEATURES,
		mine: (own) => own.deleteColumns(MAIN, 1, 1),
		theirs: type(MAIN, 2, 2, '7'),
		kinds: ['columns'],
	},
	{
		name: 'rows-moved-under-another-sheet',
		file: FEATURES,
		mine: (own) => own.insertRows(MAIN, 2, 2),
		theirs: type(2, 5, 0, '=Main!B4*2'),
		kinds: ['rows'],
	},
	{
		name: 'mixed-with-an-unknown-extension',
		file: FEATURES,
		mine: all(type(MAIN, 1, 1, '4'), (own) =>
			own.workbook.sheets[2]!.preserved.set('extLst', [UNKNOWN_EXTENSION]),
		),
		theirs: type(MAIN, 1, 1, '5'),
		kinds: ['cell', 'settings'],
	},
];

/** Another size for cells without a format of their own. */
function defaultSize(book: Workbook, size: number): void {
	const [style] = book.styles;
	book.styles[0] = { ...style!, font: { ...style!.font, size } };
}

function sliced(own: Session): string {
	return own.workbook.slicers!.slicers[0]!.name;
}

export const fixtureFile = (name: string) => new Uint8Array(readFileSync(new URL(name, folder)));
const folder = new URL('../__fixtures__/', import.meta.url);

/** The files of a case. The last one has every edit that must stay whichever side is chosen. */
export async function caseFiles({ file, start, mine, theirs, extra, part }: MergeCase) {
	const own = fixtureFile(file);
	const edited = async (bytes: Uint8Array, ...edits: (Edit | undefined)[]) => {
		const book: Workbook = await loadXlsx(bytes);
		const session = createEditSession(book);
		for (const edit of edits) edit?.(session);
		return saveXlsx(book);
	};
	/** The file with the text that a version has in the part. */
	const patched = async (bytes: Uint8Array, side: 'mine' | 'theirs') => {
		if (!part) return bytes;
		const zip = await openZip(bytes);
		const xml = await zip.file(part.name)!.async('string');
		zip.file(part.name, xml.replace(part.find, part[side]));
		return zip.generateAsync({ type: 'uint8array' });
	};
	const base = start ? await edited(own, start) : own;
	const beside =
		(row: number, text: string): Edit =>
		(session) =>
			session.setCellInput(extra ?? session.workbook.sheets.length - 1, row, 30, text);
	// Written first, since an edit can move or remove sheets.
	const [left, right] = [beside(60, 'only mine'), beside(62, 'only theirs')];
	return {
		base,
		mine: await patched(await edited(base, left, mine), 'mine'),
		theirs: await patched(await edited(base, right, theirs), 'theirs'),
		expected: {
			mine: await patched(await edited(base, left, right, mine), 'mine'),
			theirs: await patched(await edited(base, left, right, theirs), 'theirs'),
		},
	};
}

/** Typing gives a row the height that fits, which belongs to no edit of its own. */
const isFitted = (entries: ThreeEntries, key: string) =>
	parseKey(key).kind === 'rows' &&
	valuesAt(entries, key).every((row) => JSON.stringify(row ?? { size: 15 }) === '{"size":15}');

/** The entries in which two files differ, apart from what a save stamps. */
export async function differences(a: Uint8Array, b: Uint8Array): Promise<string[]> {
	const { versions, conflicts } = await prepareVersions([a, b, b], ({ names }) => names[1]);
	const read = readEntries(versions).versions;
	const entries = read.map((own) => own.entries) as unknown as ThreeEntries;
	const names = read.map(({ order, sheets }) =>
		order.map((id) => sheets.get(id)!.sheet.name).join(),
	);
	return [
		...conflicts.map(({ names: own }) => own.join()),
		...(names[0] === names[1] ? [] : [`${names[0]} / ${names[1]}`]),
		...[...changedEntries(entries).keys()]
			.filter((key) => !isFitted(entries, key))
			.map((key) => `${key} ${JSON.stringify(valuesAt(entries, key).slice(0, 2))}`),
	];
}
